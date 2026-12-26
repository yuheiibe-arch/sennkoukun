/**
 * 役割: 医師情報（常勤・定期非常勤）の動的取得（単一ミラー内の関西・関東タブ分離＆別ブック両対応）、医師マスタ照合、招待医師補完、メアド双方更新
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_SheetInit.gs
 */
const RepoDoctor = (() => {
  function normHeaderCell(h) {
    return String(h || '').normalize('NFKC').replace(/[\r\n\s]+/g, '').trim();
  }

  function buildSourceKey(url) {
    const id = UtilText.parseSpreadsheetUrl(url).spreadsheetId || '';
    const areaTag = (typeof SheetResolver !== 'undefined' && typeof SheetResolver.extractAreaTagFromUrl === 'function')
      ? SheetResolver.extractAreaTagFromUrl(url)
      : '';
    return `${id}__${areaTag}`;
  }

  function getDoctorInfoUrlsByArea(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const fallbackUrl = UtilText.cleanText(cfg[K.URL_DOCTOR_INFO]) || Config.DEFAULT_URLS.DOCTOR_INFO;
    const kantoUrl = UtilText.cleanText(cfg[K.URL_DOCTOR_INFO_KANTO]) || fallbackUrl;
    const kansaiUrl = UtilText.cleanText(cfg[K.URL_DOCTOR_INFO_KANSAI]) || fallbackUrl;
    const sameSource = buildSourceKey(kantoUrl) === buildSourceKey(kansaiUrl);

    return {
      defaultUrl: fallbackUrl,
      kantoUrl,
      kansaiUrl,
      sameSource
    };
  }

  function loadRecordsFromSingleUrl(url, period, allowedAreaLabel) {
    const schema = Config.EXTERNAL_SCHEMA.DOCTOR_INFO;
    const records = [];
    const warnings = [];
    const prefix = allowedAreaLabel ? `[${allowedAreaLabel}] ` : '';
    const visitedSheetIds = new Set();

    [
      { kind: 'DOCTOR_FULLTIME', label: '常勤' },
      { kind: 'DOCTOR_PARTTIME', label: '定期非常勤' }
    ].forEach(({ kind, label }) => {
      const res = SheetResolver.resolvePeriodMaster(url, kind, period.fiscalYear, period.term, schema);
      if (!res.ok) {
        warnings.push(`${prefix}${label}: ${res.reason}`);
        return;
      }
      const shId = res.sheet.getSheetId();
      if (visitedSheetIds.has(shId)) return;
      visitedSheetIds.add(shId);

      const vals = res.sheet.getDataRange().getDisplayValues();
      const col = res.layout.colMap;
      const rawHeadersNorm = (res.layout.rawHeaders || []).map(normHeaderCell);

      const breakNoteIdx = rawHeadersNorm.findIndex(h => h.includes('勤務備考') && h.includes('休憩'));
      const mainDutyIdx = rawHeadersNorm.findIndex(h => h === '主務' || h.includes('主務'));
      const holidayIdx = rawHeadersNorm.findIndex(h => h === '祝日' || h.includes('祝日'));
      const yearEndIdx = rawHeadersNorm.findIndex(h => h === '年末年始' || h.includes('年末年始'));
      const empTypeIdx = rawHeadersNorm.findIndex(h => h.includes('雇用形態') || h === '区分');
      const contractHourlyIdx = rawHeadersNorm.findIndex(h => h.includes('契約時給'));

      for (let r = res.layout.headerRowIndex + 1; r < vals.length; r++) {
        const row = vals[r];
        const name = UtilText.cleanText(row[col.name]);
        let note = UtilText.cleanText(row[col.note]);
        const noteWithBreak = breakNoteIdx >= 0 ? UtilText.cleanText(row[breakNoteIdx]) : '';
        if (!note && noteWithBreak) {
          note = noteWithBreak;
        }
        if (!name && !note) continue;

        const rowEmpRaw = empTypeIdx >= 0 ? UtilText.cleanText(row[empTypeIdx]) : '';
        const resolvedEmpType = (rowEmpRaw.includes('常勤') && !rowEmpRaw.includes('非常勤'))
          ? '常勤'
          : (rowEmpRaw.includes('非常勤') ? '定期非常勤' : label);

        const rawDept = UtilText.cleanText(row[col.dept]);
        const dept = rawDept.includes('内科') ? '内科' : '小児科';
        const joinDate = col.joinDate !== undefined ? UtilDate.toYmd(row[col.joinDate]) : '';
        const leaveDate = col.leaveDate !== undefined ? UtilDate.toYmd(row[col.leaveDate]) : '';
        const licenseNo = col.licenseNo !== undefined ? UtilText.cleanText(row[col.licenseNo]) : '';
        const mainDuty = mainDutyIdx >= 0 ? UtilText.cleanText(row[mainDutyIdx]) : '';
        const holidayRule = holidayIdx >= 0 ? UtilText.cleanText(row[holidayIdx]) : '';
        const yearEndRule = yearEndIdx >= 0 ? UtilText.cleanText(row[yearEndIdx]) : '';
        const contractHourlyRaw = contractHourlyIdx >= 0 ? UtilText.cleanText(row[contractHourlyIdx]) : '';

        records.push({
          sourceSheet: allowedAreaLabel ? `${res.sheetName}(${allowedAreaLabel})` : res.sheetName,
          rowNumber: r + 1,
          empType: resolvedEmpType,
          allowedArea: allowedAreaLabel || '',
          licenseNo,
          name: name || `(氏名空欄:${r + 1}行目)`,
          dept,
          joinDate,
          leaveDate,
          mainDuty,
          holidayRule,
          yearEndRule,
          contractHourlyRaw,
          note,
          displayNote: noteWithBreak || note
        });
      }
    });

    return { records, warnings };
  }

  function loadDoctorShiftRecords(period, ssOpt, optionsOpt) {
    const opts = optionsOpt || {};
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const urls = getDoctorInfoUrlsByArea(ss);

    if (opts.overrideUrl) {
      const targetArea = (opts.scopeArea === '関東' || opts.scopeArea === '関西') ? opts.scopeArea : '';
      return loadRecordsFromSingleUrl(opts.overrideUrl, period, targetArea);
    }

    if (opts.scopeArea === '関西') {
      return loadRecordsFromSingleUrl(urls.kansaiUrl, period, '関西');
    }
    if (opts.scopeArea === '関東') {
      return loadRecordsFromSingleUrl(urls.kantoUrl, period, '関東');
    }

    if (urls.sameSource) {
      return loadRecordsFromSingleUrl(urls.kantoUrl, period, '');
    }

    const kantoRes = loadRecordsFromSingleUrl(urls.kantoUrl, period, '関東');
    const kansaiRes = loadRecordsFromSingleUrl(urls.kansaiUrl, period, '関西');
    return {
      records: kantoRes.records.concat(kansaiRes.records),
      warnings: kantoRes.warnings.concat(kansaiRes.warnings)
    };
  }

  function loadDoctorMasterMap(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const res = SheetResolver.resolveGeneralMaster(
      cfg[Config.SETTING_KEYS.URL_DOCTOR_MASTER],
      Config.EXTERNAL_SCHEMA.DOCTOR_MASTER
    );
    if (!res.ok) throw new Error(`医師マスタ読込エラー: ${res.reason}`);

    const vals = res.sheet.getDataRange().getDisplayValues();
    const col = res.layout.colMap;
    const map = {};

    for (let r = res.layout.headerRowIndex + 1; r < vals.length; r++) {
      const row = vals[r];
      const lic = UtilText.cleanText(row[col.licenseNo]);
      if (!lic) continue;

      const name = UtilText.cleanText(row[col.name]);
      const email = UtilText.cleanText(row[col.email]);
      const rawDept = col.dept !== undefined ? UtilText.cleanText(row[col.dept]) : '';
      let inferredDept = '';
      if (rawDept.includes('小児科')) inferredDept = '小児科';
      else if (rawDept.includes('内科')) inferredDept = '内科';

      map[lic] = {
        licenseNo: lic,
        name,
        email,
        rawDept,
        inferredDept,
        rowNumber: r + 1
      };
    }
    return { map, sheet: res.sheet, colMap: col };
  }

  function enrichInvitedDoctorsFromMaster(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const invSh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (!invSh || invSh.getLastRow() < 2) {
      return { total: 0, updated: 0, notFound: [] };
    }

    const { map: masterMap } = loadDoctorMasterMap(ss);
    const range = invSh.getRange(2, 1, invSh.getLastRow() - 1, 7);
    const rows = range.getValues();
    const todayStr = UtilDate.toSlashYmd(new Date());
    let updated = 0;
    const notFound = [];

    const newRows = rows.map(row => {
      const lic = UtilText.cleanText(row[0]);
      if (!lic) return row;
      const m = masterMap[lic];
      if (!m) {
        notFound.push(lic);
        return row;
      }
      let changed = false;
      const next = [...row];
      next[0] = lic;
      if (!UtilText.cleanText(next[1]) && m.name) { next[1] = m.name; changed = true; }
      if (!UtilText.cleanText(next[3]) && m.inferredDept) { next[3] = m.inferredDept; changed = true; }
      if (!UtilText.cleanText(next[4]) && m.email) { next[4] = m.email; changed = true; }
      if (!UtilText.cleanText(next[5])) { next[5] = todayStr; changed = true; }
      if (next[6] === '' || next[6] === null) { next[6] = true; changed = true; }
      if (changed) updated++;
      return next;
    });

    range.setValues(newRows);
    invSh.getRange(2, 7, newRows.length, 1).insertCheckboxes();
    return { total: newRows.filter(r => r[0]).length, updated, notFound };
  }

  function updateDoctorEmailBoth(licenseNo, newEmail, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cleanLic = UtilText.cleanText(licenseNo);
    const cleanMail = UtilText.cleanText(newEmail);
    if (!cleanLic || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanMail)) {
      throw new Error('有効なメールアドレスを入力してください。');
    }

    let oldEmail = '';
    let updatedInvited = false;
    let updatedMaster = false;

    const invSh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (invSh && invSh.getLastRow() >= 2) {
      const vals = invSh.getRange(2, 1, invSh.getLastRow() - 1, 5).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (UtilText.cleanText(vals[i][0]) === cleanLic) {
          oldEmail = UtilText.cleanText(vals[i][4]);
          invSh.getRange(i + 2, 5).setValue(cleanMail);
          updatedInvited = true;
          break;
        }
      }
    }

    try {
      const { map, sheet: masterSheet, colMap } = loadDoctorMasterMap(ss);
      const target = map[cleanLic];
      if (target && colMap.email !== undefined) {
        if (!oldEmail) oldEmail = target.email;
        masterSheet.getRange(target.rowNumber, colMap.email + 1).setValue(cleanMail);
        updatedMaster = true;
      }
    } catch (e) {}

    return { oldEmail, newEmail: cleanMail, updatedInvited, updatedMaster };
  }

  return Object.freeze({
    getDoctorInfoUrlsByArea,
    loadDoctorShiftRecords,
    loadDoctorMasterMap,
    enrichInvitedDoctorsFromMaster,
    updateDoctorEmailBoth
  });
})();