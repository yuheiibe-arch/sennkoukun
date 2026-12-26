/**
 * 役割: 希望集約の「確定」データを自社サイト確定シフトCSV（30カラム・最大950件分割）用データセットへ変換する
 *       - 雇用形態: 「常勤」＝全区間 0円 ／ 「定非」「スポット」（非常勤）＝対象期の時給マスタ単価（休憩13-15時は TRUE・0円）
 *       - 所属: 「エムスリー」「民間医局」の場合は comment に改行で「紹介：〇〇」を付与（全員「先行応募」を記載）
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_*.gs, 12_Repo_DoctorEmpType.gs, 20_Domain_Wage.gs, 30_Svc_Slots.gs
 */
const SvcConfirmedCsv = (() => {
  const CHUNK_MAX_ROWS = 950;
  const CSV_HEADERS = Object.freeze([
    'departmentCode', 'email', 'date', 'startTime',
    'splitDateTime1', 'splitDateTime2', 'splitDateTime3', 'endTime',
    'splitHourlyWage1', 'splitHourlyWage2', 'splitHourlyWage3', 'hourlyWage',
    'delete', 'comment',
    'isSplitDateTime1BreakTime', 'isSplitDateTime2BreakTime', 'isSplitDateTime3BreakTime', 'isStartTimeBreakTime',
    'isPublished', 'isDoubleRecruitment',
    'doctorSubsidy1Title', 'doctorSubsidy1Money',
    'doctorSubsidy2Title', 'doctorSubsidy2Money',
    'doctorSubsidy3Title', 'doctorSubsidy3Money',
    'doctorSubsidy4Title', 'doctorSubsidy4Money',
    'doctorSubsidy5Title', 'doctorSubsidy5Money'
  ]);

  function normClinicToken(str) {
    return UtilText.normalizeKey(str)
      .replace(/[ヶヵ]/g, 'ケ')
      .replace(/ニュータウン/g, 'NT')
      .toUpperCase();
  }

  function loadDepartmentCodeLookup(mainSs, baseInfo) {
    let sh = mainSs.getSheetByName('診療科コード');
    if (!sh && typeof DocSyncMirror !== 'undefined') {
      try {
        const mId = UtilText.parseSpreadsheetUrl(DocSyncMirror.getConfiguredMirrorUrl()).spreadsheetId;
        if (mId) sh = SpreadsheetApp.openById(mId).getSheetByName('診療科コード');
      } catch (e) {}
    }
    if (!sh || sh.getLastRow() < 2) {
      return { ok: false, reason: '「診療科コード」シートが見つからないかデータがありません。', resolveCode: () => '' };
    }

    const vals = sh.getDataRange().getDisplayValues();
    const hdr = vals[0].map(h => UtilText.cleanText(h));
    const iClinic = hdr.findIndex(h => /クリニック|拠点/.test(h));
    const iDept = hdr.findIndex(h => h === '診療科' || h === '科目');
    const iCode = hdr.findIndex(h => /コード|departmentCode/i.test(h));
    if (iClinic < 0 || iCode < 0) {
      return { ok: false, reason: '「診療科コード」シートに「クリニック名」「診療科コード」列が見つかりません。', resolveCode: () => '' };
    }

    const byBaseKey = {};
    const byNormToken = {};

    for (let r = 1; r < vals.length; r++) {
      const rawClinic = UtilText.cleanText(vals[r][iClinic]);
      const rawDept = iDept >= 0 ? (UtilText.cleanText(vals[r][iDept]) || '小児科') : '小児科';
      const rawCode = UtilText.cleanText(vals[r][iCode]);
      if (!rawClinic || !rawCode) continue;

      byNormToken[`${normClinicToken(rawClinic)}__${rawDept}`] = rawCode;
      if (baseInfo && typeof baseInfo.resolveBaseKey === 'function') {
        const bKey = baseInfo.resolveBaseKey(rawClinic, rawDept);
        if (bKey) byBaseKey[bKey] = rawCode;
      }
    }

    function resolveCode(baseName, dept, baseKey) {
      const d = UtilText.cleanText(dept) || '小児科';
      if (baseKey && byBaseKey[baseKey]) return byBaseKey[baseKey];
      if (baseInfo && typeof baseInfo.resolveBaseKey === 'function') {
        const resolved = baseInfo.resolveBaseKey(baseName, d);
        if (resolved && byBaseKey[resolved]) return byBaseKey[resolved];
      }
      return byNormToken[`${normClinicToken(baseName)}__${d}`] || '';
    }

    return { ok: true, sheetName: sh.getName(), resolveCode };
  }

  function buildShiftSegments(startHour, endHour, dayRates, isFullTime) {
    const sH = Number(startHour);
    const eH = Number(endHour);
    const slices = [];

    for (let h = sH; h < eH; h++) {
      if (h >= Config.RULES.BREAK_START && h < Config.RULES.BREAK_END) {
        slices.push({ s: h, e: h + 1, isBreak: true, wage: 0 });
      } else {
        let w = 0;
        if (!isFullTime && dayRates) {
          w = h < 13 ? Number(dayRates.am || 0) : (h < 18 ? Number(dayRates.pm || 0) : Number(dayRates.nt || 0));
        }
        slices.push({ s: h, e: h + 1, isBreak: false, wage: w });
      }
    }

    const merged = [];
    slices.forEach(sl => {
      const prev = merged[merged.length - 1];
      if (prev && prev.isBreak === sl.isBreak && prev.wage === sl.wage) {
        prev.e = sl.e;
      } else {
        merged.push({ s: sl.s, e: sl.e, isBreak: sl.isBreak, wage: sl.wage });
      }
    });
    return merged;
  }

  function getPreview() {
    const ctx = SvcSlots.getCurrentContext();
    const ss = ctx.ss;
    const period = ctx.period;

    // 招待医師シートの未入力「雇用形態」をミラー（常勤◯年度／定期非常勤◯年度）から自動補完
    RepoDoctorEmpType.syncInvitedEmpTypes(ss, period, false);

    const baseInfo = RepoMaster.loadBases(ss);
    const wageTable = RepoMaster.loadWageTable(period, baseInfo, ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(period, ss);
    const deptLookup = loadDepartmentCodeLookup(ss, baseInfo);
    const mirrorLookup = RepoDoctorEmpType.buildMirrorEmpTypeLookup(period, ss);

    const invitedByLic = {};
    RepoEntry.getInvitedDoctors(ss).forEach(d => {
      invitedByLic[d.licenseNo] = d;
      const norm = RepoDoctorEmpType.normalizeLic(d.licenseNo);
      if (norm) invitedByLic[norm] = d;
    });

    const confirmedEntries = RepoEntry.getAllEntries(ss)
      .filter(e => e.status === '確定' && e.ymd >= period.startYmd && e.ymd <= period.endYmd)
      .sort((a, b) => (a.ymd !== b.ymd ? (a.ymd < b.ymd ? -1 : 1) : (a.base.localeCompare(b.base, 'ja') || (a.startHour - b.startHour))));

    const validRows = [];
    const errorRows = [];
    const doctorSummaryMap = {};

    confirmedEntries.forEach(e => {
      const normLic = RepoDoctorEmpType.normalizeLic(e.licenseNo);
      const inv = invitedByLic[e.licenseNo] || invitedByLic[normLic] || null;
      const email = UtilText.cleanText(e.email || (inv && inv.email));

      // 「所属」と「雇用形態」を厳格に独立取得
      const agency = inv ? inv.agency : '';
      const empType = (inv && inv.empTypeRaw)
        ? inv.empTypeRaw
        : RepoDoctorEmpType.detectEmpTypeFromMirror(e.licenseNo, e.name, mirrorLookup);
      const isFullTime = RepoDoctorEmpType.isFullTimeEmpType(empType);

      const resolvedBKey = baseInfo.resolveBaseKey(e.base, e.dept) || e.baseKey;
      const baseObj = baseInfo.baseByKey[resolvedBKey] || { canonical: e.base, dept: e.dept, baseKey: resolvedBKey, clinicNo: '' };
      const deptCode = deptLookup.resolveCode(baseObj.canonical || e.base, e.dept, resolvedBKey);

      const dm = UtilDate.getDayMeta(e.ymd);
      const wageClass = DomainWage.classifyWageDay(dm, holidayMap);
      const ratesForBase = DomainWage.findRatesForBase(baseObj, wageTable);
      const dayRates = ratesForBase ? ratesForBase[wageClass.dayCategory] : null;

      const segments = buildShiftSegments(e.startHour, e.endHour, dayRates, isFullTime);
      const rowIssues = [];
      if (!deptLookup.ok) rowIssues.push(deptLookup.reason);
      else if (!deptCode) rowIssues.push(`診療科コード未登録（${e.base}・${e.dept}）`);
      if (!email) rowIssues.push('メールアドレス未登録');
      if (!isFullTime && (!dayRates || segments.some(sg => !sg.isBreak && sg.wage <= 0))) {
        rowIssues.push(`非常勤の時給マスタ未登録（${e.base}・${wageClass.dayCategory}）`);
      }
      if (segments.length === 0 || segments.length > 4) {
        rowIssues.push(`区間分割数が仕様外（${segments.length}区間）`);
      }

      const commentText = agency ? `先行応募\n紹介：${agency}` : '先行応募';

      const splitDt = ['', '', ''];
      const splitWg = ['', '', ''];
      const splitBk = ['', '', ''];
      for (let i = 0; i < Math.min(3, segments.length - 1); i++) {
        splitDt[i] = `${segments[i].e}:00`;
        splitWg[i] = String(segments[i].wage);
        splitBk[i] = segments[i].isBreak ? 'TRUE' : 'FALSE';
      }
      const lastSeg = segments[segments.length - 1] || { s: e.startHour, e: e.endHour, wage: 0, isBreak: false };

      const csvRow = [
        String(deptCode),
        email,
        e.ymd,
        `${(segments[0] || lastSeg).s}:00`,
        splitDt[0], splitDt[1], splitDt[2],
        `${lastSeg.e}:00`,
        splitWg[0], splitWg[1], splitWg[2],
        String(lastSeg.wage),
        '',
        commentText,
        splitBk[0], splitBk[1], splitBk[2],
        lastSeg.isBreak ? 'TRUE' : 'FALSE',
        '',
        'FALSE',
        '', '', '', '', '', '', '', '', '', ''
      ];

      const segSummary = segments.map(sg =>
        sg.isBreak
          ? `${sg.s}:00-${sg.e}:00 [休憩 / 0円]`
          : `${sg.s}:00-${sg.e}:00 [${Number(sg.wage).toLocaleString('ja-JP')}円]`
      ).join(' → ');

      const docKey = String(e.licenseNo || e.name).trim();
      const item = {
        entryId: e.entryId,
        docKey,
        ymd: e.ymd,
        dowJa: e.dowJa,
        base: e.base,
        dept: e.dept,
        deptCode,
        licenseNo: e.licenseNo,
        name: e.name,
        email,
        agency,
        empType,
        isFullTime,
        startTime: `${(segments[0] || lastSeg).s}:00`,
        endTime: `${lastSeg.e}:00`,
        segSummary,
        commentDisplay: commentText.replace(/\n/g, ' / '),
        csvExported: Boolean(e.csvExported),
        csvExportedAt: e.csvExportedAt || '',
        issues: rowIssues,
        csvRow
      };

      if (rowIssues.length > 0) {
        errorRows.push(item);
      } else {
        validRows.push(item);
        if (!doctorSummaryMap[docKey]) {
          doctorSummaryMap[docKey] = {
            docKey,
            licenseNo: e.licenseNo,
            name: e.name,
            empType,
            isFullTime,
            agency,
            count: 0
          };
        }
        doctorSummaryMap[docKey].count++;
      }
    });

    return {
      ok: true,
      periodLabel: period.periodLabel,
      matrixSheetName: period.matrixSheetName,
      wageSheetName: wageTable.sheetName || '',
      chunkMaxRows: CHUNK_MAX_ROWS,
      csvHeaders: CSV_HEADERS,
      doctors: Object.values(doctorSummaryMap),
      validRows,
      errorRows
    };
  }

  function markExported(entryIdsInput) {
    const ids = Array.isArray(entryIdsInput) ? entryIdsInput.filter(Boolean) : [];
    if (ids.length === 0) return { ok: true, markedCount: 0, exportedAt: '' };

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const nowStr = UtilDate.nowTimestamp();
      const markedCount = RepoEntry.markEntriesCsvExported(ids, '出力済', nowStr);
      RepoEntry.appendAccessLog('ADMIN_WB', '-', '確定シフトCSV出力', '成功', `${ids.length}件`);
      return { ok: true, markedCount, exportedAt: nowStr };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function resetCsvExportedMarks(entryIdsInput) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ids = Array.isArray(entryIdsInput) ? entryIdsInput : [];
      const changed = RepoEntry.markEntriesCsvExported(ids, '', '');
      return { ok: true, changedCount: changed };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    CHUNK_MAX_ROWS,
    CSV_HEADERS,
    getPreview,
    markExported,
    exportCsvChunks: getPreview,
    resetCsvExportedMarks
  });
})();