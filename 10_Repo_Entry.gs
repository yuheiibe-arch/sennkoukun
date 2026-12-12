/**
 * 役割: 先行応募スプレッドシート内（招待医師・希望集約・月間集計・解析エラー・ログ）の読み書きを集約
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs
 */
const RepoEntry = (() => {
  /** シート1行目の見出し名から { 見出し名: 0始まり列番号 } を動的に作成する（列番号直書き禁止規約） */
  function getHeaderIndexMap(sheet) {
    if (!sheet || sheet.getLastColumn() === 0) return {};
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    const map = {};
    headers.forEach((h, i) => {
      const k = UtilText.cleanText(h);
      if (k) map[k] = i;
    });
    return map;
  }

  /** 招待医師シートの全一覧を読み込む */
  function getInvitedDoctors(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (!sh || sh.getLastRow() < 2) return [];
    const col = getHeaderIndexMap(sh);
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();

    const list = [];
    vals.forEach((row, idx) => {
      const licenseNo = UtilText.cleanText(row[col['医籍番号']]);
      if (!licenseNo) return;
      const activeRaw = row[col['有効']];
      const isActive = !(activeRaw === false || String(activeRaw).toUpperCase() === 'FALSE');
      list.push({
        rowNumber: idx + 2,
        licenseNo,
        name: UtilText.cleanText(row[col['氏名']]),
        area: UtilText.cleanText(row[col['エリア']]),
        dept: UtilText.cleanText(row[col['診療科']]),
        email: UtilText.cleanText(row[col['メールアドレス']]),
        invitedDate: UtilDate.toYmd(row[col['招待日']]),
        isActive
      });
    });
    return list;
  }

  /** 希望集約シートの全応募行をオブジェクト配列で読み込む */
  function getAllEntries(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    if (!sh || sh.getLastRow() < 2) return [];
    const col = getHeaderIndexMap(sh);
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();

    const entries = [];
    vals.forEach((row, idx) => {
      const entryId = UtilText.cleanText(row[col['明細ID']]);
      const licenseNo = UtilText.cleanText(row[col['医籍番号']]);
      const ymd = UtilDate.toYmd(row[col['日付']]);
      if (!licenseNo || !ymd) return;

      const base = UtilText.cleanText(row[col['拠点']]);
      const dept = UtilText.cleanText(row[col['診療科']]);
      entries.push({
        rowNumber: idx + 2,
        entryId: entryId || `ROW-${idx + 2}`,
        receiptId: UtilText.cleanText(row[col['受付ID']]),
        submittedAt: UtilText.cleanText(row[col['送信日時']]),
        licenseNo,
        name: UtilText.cleanText(row[col['氏名']]),
        email: UtilText.cleanText(row[col['メールアドレス']]),
        area: UtilText.cleanText(row[col['エリア']]),
        base,
        dept,
        baseKey: `${base}__${dept}`,
        ymd,
        ym: ymd.slice(0, 7),
        dowJa: UtilText.cleanText(row[col['曜日']]),
        startHour: Number(row[col['開始']]),
        endHour: Number(row[col['終了']]),
        hours: Number(row[col['時間']]),
        dailyWage: row[col['日給']] === '' ? null : Number(row[col['日給']]),
        wageDetail: UtilText.cleanText(row[col['時給内訳']]),
        isProvisional: Boolean(row[col['仮時給フラグ']]),
        status: UtilText.cleanText(row[col['ステータス']]) || '未処理',
        hasOverlap: Boolean(row[col['被りフラグ']]),
        monthlyConfirmedHours: Number(row[col['当月確定累計']] || 0),
        mailStatus: UtilText.cleanText(row[col['メール状態']]) || '未送信',
        mailAt: UtilText.cleanText(row[col['メール日時']]),
        draftId: UtilText.cleanText(row[col['下書きID']]),
        staffName: UtilText.cleanText(row[col['担当者']])
      });
    });
    return entries;
  }

  /** 希望集約シートへ新規応募行を末尾に一括追記する（行ズレ事故防止のためソートはしない） */
  function appendEntries(entryObjects, ssOpt) {
    if (!entryObjects || entryObjects.length === 0) return;
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    const headers = Config.LOCAL_HEADERS.ENTRIES;

    const rows = entryObjects.map(e => {
      const map = {
        '明細ID': e.entryId, '受付ID': e.receiptId, '送信日時': e.submittedAt,
        '医籍番号': e.licenseNo, '氏名': e.name, 'メールアドレス': e.email,
        'エリア': e.area, '拠点': e.base, '診療科': e.dept,
        '日付': UtilDate.toSlashYmd(e.ymd), '曜日': e.dowJa,
        '開始': e.startHour, '終了': e.endHour, '時間': e.hours,
        '日給': e.dailyWage !== null ? e.dailyWage : '',
        '時給内訳': e.wageDetail, '仮時給フラグ': Boolean(e.isProvisional),
        'ステータス': e.status || '未処理', '被りフラグ': Boolean(e.hasOverlap),
        '当月確定累計': e.monthlyConfirmedHours || 0,
        'メール状態': e.mailStatus || '未送信', 'メール日時': e.mailAt || '',
        '下書きID': e.draftId || '', '担当者': e.staffName || ''
      };
      return headers.map(h => map[h]);
    });

    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, rows.length, headers.length).setValues(rows);
  }

  /** 希望集約シート全体の「被りフラグ」「当月確定累計」（またはソート済み全行）を一括反映する */
  function writeEntriesAll(entryObjects, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    const headers = Config.LOCAL_HEADERS.ENTRIES;
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).clearContent();
    }
    appendEntries(entryObjects, ss);
  }

  /** 月間集計シートを一括更新する */
  function replaceMonthlySummary(summaryRows, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.MONTHLY);
    if (!sh) return;
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 9).clearContent();
    if (summaryRows.length > 0) sh.getRange(2, 1, summaryRows.length, 9).setValues(summaryRows);
  }

  /** 解析エラーシートを最新の検出結果で一括置き換えする */
  function replaceParseErrors(errorItems, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ERRORS);
    if (!sh) return;
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).clearContent();
    if (!errorItems || errorItems.length === 0) return;
    const nowStr = UtilDate.nowTimestamp();
    const rows = errorItems.map(err => [
      nowStr, err.category || '解析警告', err.sourceSheet || '',
      err.target || '', err.message || '', err.snippet || ''
    ]);
    sh.getRange(2, 1, rows.length, 6).setValues(rows);
  }

  /** アクセスログに1行追記する */
  function appendAccessLog(token, licenseNo, action, result, detail, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.LOGS);
    if (!sh) return;
    sh.appendRow([
      UtilDate.nowTimestamp(),
      UtilText.cleanText(token).slice(0, 36),
      UtilText.cleanText(licenseNo),
      action,
      result,
      UtilText.cleanText(detail)
    ]);
  }

  return Object.freeze({
    getHeaderIndexMap,
    getInvitedDoctors,
    getAllEntries,
    appendEntries,
    writeEntriesAll,
    replaceMonthlySummary,
    replaceParseErrors,
    appendAccessLog
  });
})();