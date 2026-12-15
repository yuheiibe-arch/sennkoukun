/**
 * 役割: 期別アーカイブ対象（20XX上期 / 20XX下期）の動的検出と、「先行応募確認」からの期別シート振り分け保存
 * 依存: 01_Util_Date.gs
 */
const SvcArchivePeriodsRepo = (() => {
  const PERIOD_SHEET_RE = /^(20\d{2})(上期|下期)$/;

  function toYmdSafe(val) {
    if (typeof UtilDate !== 'undefined' && typeof UtilDate.toYmd === 'function') {
      const d = UtilDate.toYmd(val);
      if (d) return d;
    }
    if (val instanceof Date && !isNaN(val.getTime())) {
      return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd');
    }
    const s = String(val || '').trim().normalize('NFKC');
    const m = s.match(/^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
    return m ? `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}` : '';
  }

  function resolvePeriodName(ymd) {
    const clean = toYmdSafe(ymd);
    if (!clean) return '';
    const y = Number(clean.slice(0, 4));
    const m = Number(clean.slice(5, 7));
    if (m >= 4 && m <= 9) return `${y}上期`;
    if (m >= 10) return `${y}下期`;
    return `${y - 1}下期`;
  }

  function comparePeriodDesc(a, b) {
    const ma = String(a).match(PERIOD_SHEET_RE);
    const mb = String(b).match(PERIOD_SHEET_RE);
    if (!ma || !mb) return String(b).localeCompare(String(a), 'ja');
    const scoreA = Number(ma[1]) * 10 + (ma[2] === '下期' ? 2 : 1);
    const scoreB = Number(mb[1]) * 10 + (mb[2] === '下期' ? 2 : 1);
    return scoreB - scoreA; // 新しい期を先頭に並べる
  }

  /** スプレッドシート内の「20XX上期/下期」シート＋「先行応募確認」内の日付から期一覧を動的に返す */
  function listAvailablePeriods(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const periodSet = new Set();

    ss.getSheets().forEach(sh => {
      const name = String(sh.getName() || '').trim();
      if (PERIOD_SHEET_RE.test(name)) periodSet.add(name);
    });

    const confirmSh = ss.getSheetByName('先行応募確認');
    if (confirmSh && confirmSh.getLastRow() >= 5) {
      const numRows = confirmSh.getLastRow() - 4;
      const dateVals = confirmSh.getRange(5, 1, numRows, 1).getDisplayValues();
      for (let i = 0; i < dateVals.length; i++) {
        const pName = resolvePeriodName(dateVals[i][0]);
        if (pName) periodSet.add(pName);
      }
    }

    return Array.from(periodSet).sort(comparePeriodDesc);
  }

  /** 「先行応募確認」のデータを検出し、存在するすべての期（または指定期）のシートへ動的にアーカイブ出力する */
  function archiveFromConfirmSheet(opts) {
    const options = opts || {};
    const removeFromSource = Boolean(options.removeFromSource);
    const filterSet = Array.isArray(options.targetPeriods) && options.targetPeriods.length > 0
      ? new Set(options.targetPeriods)
      : null;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const srcSh = ss.getSheetByName('先行応募確認');
    if (!srcSh || srcSh.getLastRow() < 5) {
      return { ok: false, message: '「先行応募確認」に5行目以降のデータがありません。', archived: {} };
    }

    const lastRow = srcSh.getLastRow();
    const lastCol = srcSh.getLastColumn();
    const vals = srcSh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const headers = vals.slice(0, 4);
    const buckets = {};
    const deleteRows1Based = [];

    for (let r = 4; r < vals.length; r++) {
      const pName = resolvePeriodName(vals[r][0]);
      if (!pName) continue;
      if (filterSet && !filterSet.has(pName)) continue;

      if (!buckets[pName]) buckets[pName] = [];
      buckets[pName].push(vals[r]);
      deleteRows1Based.push(r + 1);
    }

    const archived = {};
    Object.keys(buckets).sort(comparePeriodDesc).forEach(pName => {
      const rows = buckets[pName];
      let archSh = ss.getSheetByName(pName);
      if (!archSh) archSh = ss.insertSheet(pName);
      else archSh.clearContents();

      const out = headers.concat(rows);
      archSh.getRange(1, 1, out.length, lastCol).setValues(out);
      archived[pName] = rows.length;
    });

    if (removeFromSource && deleteRows1Based.length > 0) {
      for (let i = deleteRows1Based.length - 1; i >= 0; i--) {
        srcSh.deleteRow(deleteRows1Based[i]);
      }
    }

    return { ok: true, removeFromSource, archived };
  }

  return Object.freeze({
    PERIOD_SHEET_RE,
    toYmdSafe,
    resolvePeriodName,
    listAvailablePeriods,
    archiveFromConfirmSheet
  });
})();