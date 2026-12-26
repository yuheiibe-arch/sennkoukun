/**
 * 役割: ミラーの「常勤◯年度」「定期非常勤◯年度」からの雇用形態（常勤／定非／スポット）自動判定・一括補完・個別更新
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 10_Repo_Doctor.gs, 12a_Repo_DoctorEmpType_Schema.gs
 */
const RepoDoctorEmpType = (() => {
  const EMP_TYPES = Object.freeze(['常勤', '定非', 'スポット']);
  const AGENCY_LIST = Object.freeze(['エムスリー', '民間医局']);

  function schema() {
    if (typeof RepoDoctorEmpTypeSchema === 'undefined') {
      throw new Error('12a_Repo_DoctorEmpType_Schema.gs が見つかりません。ファイルを作成して保存してください。');
    }
    return RepoDoctorEmpTypeSchema;
  }

  function normalizeLic(v) { return schema().normalizeLic(v); }
  function normalizePersonName(v) { return schema().normalizePersonName(v); }
  function normalizeAgency(v) { return schema().normalizeAgency(v); }
  function normalizeEmpType(v) { return schema().normalizeEmpType(v); }
  function isFullTimeEmpType(v) { return schema().isFullTimeEmpType(v); }
  function ensureInvitedSheetColumns(sh) { return schema().ensureInvitedSheetColumns(sh); }
  function applyColumnValidations(sh, col) { return schema().applyColumnValidations(sh, col); }

  function buildMirrorEmpTypeLookup(periodOpt, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    let period = periodOpt;
    if (!period) {
      const cfg = RepoSheetInit.readSettingsMap(ss);
      const K = Config.SETTING_KEYS;
      period = UtilDate.resolveTargetPeriod(new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]);
    }

    const fullTimeLics = new Set();
    const fullTimeNames = new Set();
    const partTimeLics = new Set();
    const partTimeNames = new Set();
    const recordsWithLicByName = {};

    try {
      const docRes = RepoDoctor.loadDoctorShiftRecords(period, ss);
      (docRes.records || []).forEach(r => {
        const joinOk = !r.joinDate || r.joinDate <= period.endYmd;
        const leaveOk = !r.leaveDate || r.leaveDate >= period.startYmd;
        if (!joinOk || !leaveOk) return;

        const nLic = normalizeLic(r.licenseNo);
        const nName = normalizePersonName(r.name);
        if (nName && nLic) {
          if (!recordsWithLicByName[nName]) recordsWithLicByName[nName] = new Set();
          recordsWithLicByName[nName].add(nLic);
        }

        if (r.empType === '常勤') {
          if (nLic) fullTimeLics.add(nLic);
          if (nName && !nName.startsWith('氏名空欄')) fullTimeNames.add(nName);
        } else if (r.empType === '定期非常勤') {
          if (nLic) partTimeLics.add(nLic);
          if (nName && !nName.startsWith('氏名空欄')) partTimeNames.add(nName);
        }
      });
    } catch (e) {}

    return { fullTimeLics, fullTimeNames, partTimeLics, partTimeNames, recordsWithLicByName };
  }

  function detectEmpTypeFromMirror(licenseNo, doctorName, lookup) {
    if (!lookup) return 'スポット';
    const nLic = normalizeLic(licenseNo);
    const nName = normalizePersonName(doctorName);

    if (nLic) {
      if (lookup.fullTimeLics.has(nLic)) return '常勤';
      if (lookup.partTimeLics.has(nLic)) return '定非';
    }

    if (nName) {
      const sheetLicsForName = lookup.recordsWithLicByName[nName];
      const hasConflictingLic = Boolean(nLic && sheetLicsForName && sheetLicsForName.size > 0 && !sheetLicsForName.has(nLic));
      if (!hasConflictingLic) {
        if (lookup.fullTimeNames.has(nName)) return '常勤';
        if (lookup.partTimeNames.has(nName)) return '定非';
      }
    }

    return 'スポット';
  }

  function syncInvitedEmpTypes(ssOpt, periodOpt, overwriteAllOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (!sh) return { updated: 0 };

    const col = ensureInvitedSheetColumns(sh);
    applyColumnValidations(sh, col);
    if (sh.getLastRow() < 2 || col['雇用形態'] === undefined) return { updated: 0 };

    const numRows = sh.getLastRow() - 1;
    const vals = sh.getRange(2, 1, numRows, sh.getLastColumn()).getValues();
    const empColIdx = col['雇用形態'];
    const licColIdx = col['医籍番号'];
    const nameColIdx = col['氏名'];

    const needLookup = overwriteAllOpt || vals.some(r => {
      const hasDoc = UtilText.cleanText(r[licColIdx]) || UtilText.cleanText(r[nameColIdx]);
      return hasDoc && !normalizeEmpType(r[empColIdx]);
    });
    if (!needLookup) return { updated: 0 };

    const lookup = buildMirrorEmpTypeLookup(periodOpt, ss);
    const empOut = vals.map(r => [r[empColIdx]]);
    let updated = 0;

    for (let i = 0; i < numRows; i++) {
      const lic = UtilText.cleanText(vals[i][licColIdx]);
      const name = UtilText.cleanText(vals[i][nameColIdx]);
      if (!lic && !name) continue;

      const curNorm = normalizeEmpType(vals[i][empColIdx]);
      if (!overwriteAllOpt && curNorm) {
        if (vals[i][empColIdx] !== curNorm) {
          empOut[i][0] = curNorm;
          updated++;
        }
        continue;
      }

      const detected = detectEmpTypeFromMirror(lic, name, lookup);
      if (empOut[i][0] !== detected) {
        empOut[i][0] = detected;
        updated++;
      }
    }

    if (updated > 0) {
      sh.getRange(2, empColIdx + 1, numRows, 1).setValues(empOut);
    }
    return { updated };
  }

  function updateInvitedDoctorEmpType(licenseNoInput, empTypeInput, ssOpt) {
    const targetLic = normalizeLic(licenseNoInput);
    const rawLic = UtilText.cleanText(licenseNoInput);
    const nextEmp = normalizeEmpType(empTypeInput);
    if (!rawLic && !targetLic) throw new Error('医籍番号が指定されていません。');
    if (!nextEmp) throw new Error('雇用形態は「常勤」「定非」「スポット」のいずれかを指定してください。');

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName(Config.SHEETS.INVITED);
      if (!sh || sh.getLastRow() < 2) throw new Error('「招待医師」シートに対象データがありません。');

      const col = ensureInvitedSheetColumns(sh);
      applyColumnValidations(sh, col);
      const numRows = sh.getLastRow() - 1;
      const vals = sh.getRange(2, 1, numRows, sh.getLastColumn()).getValues();
      let updatedCount = 0;

      for (let i = 0; i < numRows; i++) {
        const rowLic = UtilText.cleanText(vals[i][col['医籍番号']]);
        const rowNorm = normalizeLic(rowLic);
        if ((targetLic && rowNorm === targetLic) || (rawLic && rowLic === rawLic)) {
          sh.getRange(i + 2, col['雇用形態'] + 1).setValue(nextEmp);
          updatedCount++;
        }
      }

      if (updatedCount === 0) {
        throw new Error(`招待医師シートに該当医師（${rawLic}）が見つかりませんでした。`);
      }

      return {
        ok: true,
        licenseNo: rawLic,
        empType: nextEmp,
        isFullTime: isFullTimeEmpType(nextEmp),
        updatedCount
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    EMP_TYPES,
    AGENCY_LIST,
    normalizeLic,
    normalizePersonName,
    normalizeAgency,
    normalizeEmpType,
    isFullTimeEmpType,
    ensureInvitedSheetColumns,
    applyColumnValidations,
    buildMirrorEmpTypeLookup,
    detectEmpTypeFromMirror,
    syncInvitedEmpTypes,
    updateInvitedDoctorEmpType
  });
})();