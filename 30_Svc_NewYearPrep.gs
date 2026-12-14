/**
 * 役割: 新年度データ取り込み・公開範囲祝日更新・過去枠上書き/アーカイブ・期別集計の連携
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 10_Repo_Calendar.gs, 10_Repo_RecruitmentBoard.gs, 30_Svc_Slots.gs
 */
const SvcNewYearPrep = (() => {
  function getDoctorInfoSpreadsheetId(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    return UtilText.cleanText(
      cfg['ID_医師情報スプレッドシート'] ||
      cfg['URL_医師情報スプレッドシート'] ||
      '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA'
    );
  }

  function inspectReferenceDoctors(targetYear) {
    const yr = String(targetYear || new Date().getFullYear());
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const docSsId = getDoctorInfoSpreadsheetId(ss);
    const docSs = SpreadsheetApp.openById(docSsId);

    const matchedSheets = docSs.getSheets().filter(sh => {
      const name = String(sh.getName() || '').trim();
      if (/紹介会社|調整リスト|退避/.test(name)) return false;
      return name.indexOf(yr) !== -1 && (/常勤|定期非常勤/.test(name));
    });

    const licSet = new Set();
    const patternSamples = [];
    matchedSheets.forEach(sh => {
      const vals = sh.getDataRange().getDisplayValues();
      if (vals.length < 2) return;
      const headers = vals[0].map(h => UtilText.cleanText(h));
      const licCol = headers.findIndex(h => h.indexOf('医籍') !== -1);
      const noteCol = headers.findIndex(h => /勤務備考|備考|隔週|パターン/.test(h));
      for (let r = 1; r < vals.length; r++) {
        if (licCol >= 0) {
          const lic = String(vals[r][licCol] || '').replace(/[^0-9]/g, '');
          if (lic) licSet.add(lic);
        }
        if (noteCol >= 0 && vals[r][noteCol] && patternSamples.length < 8) {
          patternSamples.push(`${sh.getName()} ${r + 1}行: ${String(vals[r][noteCol]).slice(0, 80)}`);
        }
      }
    });

    return {
      spreadsheetId: docSsId,
      sheetNames: matchedSheets.map(s => s.getName()),
      doctorCount: licSet.size,
      patternSamples
    };
  }

  function archiveCurrentEntriesToPeriodSheet(ss, periodLabel) {
    const entrySh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    const sheetName = UtilText.cleanText(periodLabel) || '過去応募アーカイブ';
    if (!entrySh || entrySh.getLastRow() < 2) {
      return { sheetName, movedCount: 0 };
    }
    const lastCol = entrySh.getLastColumn();
    const headers = entrySh.getRange(1, 1, 1, lastCol).getValues()[0];
    const rows = entrySh.getRange(2, 1, entrySh.getLastRow() - 1, lastCol).getValues();

    let archSh = ss.getSheetByName(sheetName);
    if (!archSh) {
      archSh = ss.insertSheet(sheetName);
      archSh.getRange(1, 1, 1, lastCol).setValues([headers]);
    }
    const startDestRow = Math.max(2, archSh.getLastRow() + 1);
    archSh.getRange(startDestRow, 1, rows.length, lastCol).setValues(rows);
    entrySh.getRange(2, 1, rows.length, lastCol).clearContent();
    return { sheetName, movedCount: rows.length };
  }

  function runNewYearPreparation(targetYear, targetTerm) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const yr = Number(targetYear) || 2027;
    const term = targetTerm === '下期' ? '下期' : '上期';

    const refInfo = inspectReferenceDoctors(yr);
    const holRes = RepoCalendar.refreshHolidaysFromCabinetOffice(ss);

    const setSh = ss.getSheetByName(Config.SHEETS.SETTINGS);
    if (setSh && setSh.getLastRow() >= 2) {
      const rows = setSh.getRange(2, 1, setSh.getLastRow() - 1, 2).getValues();
      rows.forEach(([k], idx) => {
        if (k === Config.SETTING_KEYS.TARGET_YEAR) setSh.getRange(idx + 2, 2).setValue(yr);
        if (k === Config.SETTING_KEYS.TARGET_TERM) setSh.getRange(idx + 2, 2).setValue(term);
      });
    }

    const prevPeriod = UtilDate.resolveTargetPeriod(new Date(), yr, term, true);
    const prevArchiveLabel = term === '上期' ? `${yr - 1}下期` : `${yr}上期`;
    const archiveRes = archiveCurrentEntriesToPeriodSheet(ss, prevArchiveLabel);

    SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: false });
    const boardRes = RepoRecruitmentBoard.generateRecruitmentBoard(ss);

    return {
      ok: true,
      periodLabel: prevPeriod.periodLabel,
      refInfo,
      holidayCount: holRes.count,
      holidayWarning: holRes.warning || '',
      archiveRes,
      boardCount: boardRes.count || 0
    };
  }

  function loadConfirmSheetHistoryByPeriod() {
    if (typeof DebugConfirmHistoryDisposable !== 'undefined' && typeof DebugConfirmHistoryDisposable.runPreviewConfirmHistoryByPeriod === 'function') {
      return DebugConfirmHistoryDisposable.runPreviewConfirmHistoryByPeriod();
    }
    return { periods: {} };
  }

  return Object.freeze({
    inspectReferenceDoctors,
    archiveCurrentEntriesToPeriodSheet,
    runNewYearPreparation,
    loadConfirmSheetHistoryByPeriod
  });
})();