/**
 * 役割: 先行応募スプレッドシート内（招待医師・希望集約・月間集計・解析エラー・ログ）の読み書きと拡張列自動補完を集約
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs
 */
const RepoEntry = (() => {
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

  function ensureColumnsExist(sheet, requiredHeaders) {
    if (!sheet) return {};
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, requiredHeaders.length)
        .setValues([requiredHeaders])
        .setFontWeight('bold')
        .setBackground('#E8F0FE');
      sheet.setFrozenRows(1);
      return getHeaderIndexMap(sheet);
    }
    let colMap = getHeaderIndexMap(sheet);
    const missing = requiredHeaders.filter(h => colMap[h] === undefined);
    if (missing.length > 0) {
      const startCol1 = sheet.getLastColumn() + 1;
      sheet.getRange(1, startCol1, 1, missing.length)
        .setValues([missing])
        .setFontWeight('bold')
        .setBackground('#E8F0FE');
      colMap = getHeaderIndexMap(sheet);
    }
    return colMap;
  }

  function normalizeAgencyValue(rawVal) {
    const s = UtilText.cleanText(rawVal);
    if (!s) return '';
    if (/エムスリー|m3/i.test(s)) return 'エムスリー';
    if (/民間医局|メディカル・?プリンシプル|medical[\s\-]*principle/i.test(s)) return '民間医局';
    return '';
  }

  /** 招待医師シートの全一覧を読み込む（所属元：エムスリー／民間医局、招待日、案内送信状態を含む） */
  function getInvitedDoctors(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (!sh) return [];
    const col = ensureColumnsExist(sh, ['医籍番号', '氏名', 'エリア', '診療科', 'メールアドレス', '招待日', '有効', '所属元', '案内送信状態']);
    if (sh.getLastRow() < 2) return [];

    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    const agencyColIdx = col['所属元'] !== undefined ? col['所属元'] : col['所属'];
    const statusColIdx = col['案内送信状態'];

    const list = [];
    vals.forEach((row, idx) => {
      const licenseNo = UtilText.cleanText(row[col['医籍番号']]);
      if (!licenseNo) return;
      const activeRaw = row[col['有効']];
      const isActive = !(activeRaw === false || String(activeRaw).toUpperCase() === 'FALSE');
      const invitedYmd = UtilDate.toYmd(row[col['招待日']]);
      const invitedDateSlash = invitedYmd ? UtilDate.toSlashYmd(invitedYmd) : UtilText.cleanText(row[col['招待日']]);
      const rawInviteState = statusColIdx !== undefined ? UtilText.cleanText(row[statusColIdx]) : '';
      const agency = agencyColIdx !== undefined ? normalizeAgencyValue(row[agencyColIdx]) : '';

      const isExplicitUnlocked = rawInviteState === '再送許可' || rawInviteState === 'ロック解除';
      const inviteSentLocked = !isExplicitUnlocked && Boolean(rawInviteState.includes('送信済'));

      list.push({
        rowNumber: idx + 2,
        licenseNo,
        name: UtilText.cleanText(row[col['氏名']]),
        area: UtilText.cleanText(row[col['エリア']]),
        dept: UtilText.cleanText(row[col['診療科']]) || '小児科',
        email: UtilText.cleanText(row[col['メールアドレス']]),
        invitedDate: invitedYmd,
        invitedDateSlash,
        isActive,
        agency,
        isM3: agency === 'エムスリー',
        isMinkan: agency === '民間医局',
        hasAgency: agency === 'エムスリー' || agency === '民間医局',
        inviteMailStatus: rawInviteState,
        inviteSentLocked
      });
    });
    return list;
  }

  function markInvitedDoctorsSent(licenseNos, sentDateSlash, statusLabel, ssOpt) {
    const targetSet = new Set((licenseNos || []).map(x => UtilText.cleanText(x)).filter(Boolean));
    if (targetSet.size === 0) return 0;

    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.INVITED);
    if (!sh || sh.getLastRow() < 2) return 0;

    const col = ensureColumnsExist(sh, ['医籍番号', '氏名', 'エリア', '診療科', 'メールアドレス', '招待日', '有効', '所属元', '案内送信状態']);
    const licCol = col['医籍番号'];
    const dateCol1 = col['招待日'] + 1;
    const stCol1 = col['案内送信状態'] + 1;

    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    let updated = 0;
    vals.forEach((row, idx) => {
      const lic = UtilText.cleanText(row[licCol]);
      if (!targetSet.has(lic)) return;
      const r1 = idx + 2;
      if (sentDateSlash) {
        sh.getRange(r1, dateCol1).setValue(sentDateSlash);
      }
      sh.getRange(r1, stCol1).setValue(statusLabel);
      updated++;
    });
    return updated;
  }

  function getAllEntries(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    if (!sh) return [];
    const col = ensureColumnsExist(sh, Config.LOCAL_HEADERS.ENTRIES);
    if (sh.getLastRow() < 2) return [];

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
        staffName: UtilText.cleanText(row[col['担当者']]),
        agencyMailStatus: col['紹介会社メール状態'] !== undefined ? (UtilText.cleanText(row[col['紹介会社メール状態']]) || '未送信') : '未送信',
        agencyMailAt: col['紹介会社メール日時'] !== undefined ? UtilText.cleanText(row[col['紹介会社メール日時']]) : ''
      });
    });
    return entries;
  }

  function appendEntries(entryObjects, ssOpt) {
    if (!entryObjects || entryObjects.length === 0) return;
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    ensureColumnsExist(sh, Config.LOCAL_HEADERS.ENTRIES);
    const actualHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => UtilText.cleanText(h));

    const rows = entryObjects.map(e => {
      const map = {
        '明細ID': e.entryId, '受付ID': e.receiptId, '送信日時': e.submittedAt,
        '医籍番号': e.licenseNo, '氏名': e.name, 'メールアドレス': e.email,
        'エリア': e.area, '拠点': e.base, '診療科': e.dept,
        '日付': UtilDate.toSlashYmd(e.ymd), '曜日': e.dowJa,
        '開始': e.startHour, '終了': e.endHour, '時間': e.hours,
        '日給': e.dailyWage !== null && e.dailyWage !== undefined ? e.dailyWage : '',
        '時給内訳': e.wageDetail, '仮時給フラグ': Boolean(e.isProvisional),
        'ステータス': e.status || '未処理', '被りフラグ': Boolean(e.hasOverlap),
        '当月確定累計': e.monthlyConfirmedHours || 0,
        'メール状態': e.mailStatus || '未送信', 'メール日時': e.mailAt || '',
        '下書きID': e.draftId || '', '担当者': e.staffName || '',
        '紹介会社メール状態': e.agencyMailStatus || '未送信',
        '紹介会社メール日時': e.agencyMailAt || ''
      };
      return actualHeaders.map(h => map[h] !== undefined ? map[h] : '');
    });

    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, rows.length, actualHeaders.length).setValues(rows);
  }

  function writeEntriesAll(entryObjects, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.ENTRIES);
    ensureColumnsExist(sh, Config.LOCAL_HEADERS.ENTRIES);
    const totalCols = sh.getLastColumn();
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, totalCols).clearContent();
    }
    appendEntries(entryObjects, ss);
  }

  function replaceMonthlySummary(summaryRows, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.MONTHLY);
    if (!sh) return;
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 9).clearContent();
    if (summaryRows.length > 0) sh.getRange(2, 1, summaryRows.length, 9).setValues(summaryRows);
  }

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
    ensureColumnsExist,
    normalizeAgencyValue,
    getInvitedDoctors,
    markInvitedDoctorsSent,
    getAllEntries,
    appendEntries,
    writeEntriesAll,
    replaceMonthlySummary,
    replaceParseErrors,
    appendAccessLog
  });
})();