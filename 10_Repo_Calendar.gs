/**
 * 役割: 内閣府祝日CSV（Shift_JIS）の取得・キャッシュ管理、および未充足報告シート（休館日）の動的読み込み
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_SheetInit.gs
 */
const RepoCalendar = (() => {
  /** ローカルの「祝日」シートから { 'YYYY-MM-DD': '祝日名' } マップを読み取る */
  function readCachedHolidays(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.HOLIDAYS);
    const map = {};
    if (!sh || sh.getLastRow() < 2) return map;
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([dt, name]) => {
      const ymd = UtilDate.toYmd(dt);
      if (ymd) map[ymd] = UtilText.cleanText(name) || '祝日';
    });
    return map;
  }

  /**
   * 内閣府の公式 syukujitsu.csv (Shift_JIS) を取得して「祝日」シートを更新する。
   * 失敗時は前回キャッシュを維持しエラーメッセージを返す。
   */
  function refreshHolidaysFromCabinetOffice(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.HOLIDAYS);
    if (!sh) throw new Error('祝日シートが存在しません。初期セットアップを実行してください。');

    try {
      const resp = UrlFetchApp.fetch(Config.DEFAULT_URLS.HOLIDAY_CSV, { muteHttpExceptions: true });
      if (resp.getResponseCode() !== 200) {
        throw new Error(`HTTP ${resp.getResponseCode()}`);
      }
      const csvText = resp.getContentText('Shift_JIS');
      const parsed = Utilities.parseCsv(csvText);
      const nowStr = UtilDate.nowTimestamp();
      const rows = [];
      const map = {};

      for (let i = 1; i < parsed.length; i++) {
        const ymd = UtilDate.toYmd(parsed[i][0]);
        const name = UtilText.cleanText(parsed[i][1]);
        if (!ymd || ymd < '2020-01-01') continue;
        rows.push([ymd, name, nowStr]);
        map[ymd] = name;
      }

      if (rows.length === 0) throw new Error('CSVから有効な祝日行を抽出できませんでした');

      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
      sh.getRange(2, 1, rows.length, 3).setValues(rows);
      return { ok: true, count: rows.length, map, usedCache: false, warning: '' };
    } catch (e) {
      const cached = readCachedHolidays(ss);
      return {
        ok: Object.keys(cached).length > 0,
        count: Object.keys(cached).length,
        map: cached,
        usedCache: true,
        warning: `内閣府祝日CSVの取得に失敗したため前回キャッシュを使用しました（原因: ${e.message}）`
      };
    }
  }

  /** 祝日マップを取得する（キャッシュが空なら自動取得を試みる） */
  function getHolidayMap(period, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    let map = readCachedHolidays(ss);
    let warning = '';

    if (Object.keys(map).length === 0) {
      const res = refreshHolidaysFromCabinetOffice(ss);
      map = res.map;
      warning = res.warning;
    }

    if (period && period.endYmd) {
      const endYear = period.endYmd.slice(0, 4);
      const hasEndYear = Object.keys(map).some(ymd => ymd.startsWith(endYear));
      if (!hasEndYear) {
        const msg = `${endYear}年の祝日データが祝日シートに未掲載です（内閣府公表後に祝日更新を実行してください）`;
        warning = warning ? `${warning} / ${msg}` : msg;
      }
    }
    return { map, warning };
  }

  /** 時間帯区分文字列（全日／午前／午後夜間）を対象時間配列に変換する */
  function resolveClosedHours(slotLabel, closeHour) {
    const s = UtilText.normalizeKey(slotLabel);
    if (s === '午前') return UtilDate.expandWorkHours(9, 13);
    if (s === '午後夜間') return UtilDate.expandWorkHours(15, closeHour);
    if (s === '午後') return UtilDate.expandWorkHours(15, 18);
    if (s === '夜間') return UtilDate.expandWorkHours(18, closeHour);
    return UtilDate.expandWorkHours(9, closeHour);
  }

  /**
   * 未充足報告シートの「休館日」シートを読み込み、
   * { `${baseKey}__${ymd}`: Set<hour> } の休診時間マップを返す（「全拠点」は内科含む全拠点に適用）
   */
  function loadClosedDaysMap(period, baseInfo, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const url = UtilText.cleanText(cfg[Config.SETTING_KEYS.URL_CLOSED_DAYS]);

    if (!url) {
      return {
        closedMap: {},
        warnings: ['設定シートの「URL_未充足報告シート（休館日）」が未入力のため休診日除外をスキップしました']
      };
    }

    const res = SheetResolver.resolveGeneralMaster(url, Config.EXTERNAL_SCHEMA.CLOSED_DAYS);
    if (!res.ok) {
      return { closedMap: {}, warnings: [`休館日シート読込エラー: ${res.reason}`] };
    }

    const vals = res.sheet.getDataRange().getValues();
    const col = res.layout.colMap;
    const closedMap = {};
    const unmatchedRows = [];

    const addClosedHours = (baseObj, ymd, timeLabel) => {
      const key = `${baseObj.baseKey}__${ymd}`;
      if (!closedMap[key]) closedMap[key] = new Set();
      resolveClosedHours(timeLabel, baseObj.closeHour).forEach(h => closedMap[key].add(h));
    };

    for (let r = res.layout.headerRowIndex + 1; r < vals.length; r++) {
      const row = vals[r];
      const ymd = UtilDate.toYmd(row[col.date]);
      if (!ymd) continue;
      if (period && (ymd < period.startYmd || ymd > period.endYmd)) continue;

      const rawBase = UtilText.cleanText(row[col.baseName]);
      const rawDept = col.dept !== undefined ? UtilText.cleanText(row[col.dept]) : '';
      const timeSlot = UtilText.cleanText(row[col.timeSlot]) || '全日';
      if (!rawBase) continue;

      if (UtilText.normalizeKey(rawBase) === '全拠点') {
        baseInfo.bases.forEach(b => addClosedHours(b, ymd, timeSlot));
        continue;
      }

      const baseKey = baseInfo.resolveBaseKey(rawBase, rawDept);
      if (!baseKey || !baseInfo.baseByKey[baseKey]) {
        unmatchedRows.push({
          rowNumber: r + 1,
          sheetName: res.sheetName,
          rawBase: `${rawBase}(${rawDept})`,
          ymd
        });
        continue;
      }
      addClosedHours(baseInfo.baseByKey[baseKey], ymd, timeSlot);
    }

    return { closedMap, unmatchedRows, warnings: [] };
  }

  return Object.freeze({
    refreshHolidaysFromCabinetOffice,
    getHolidayMap,
    loadClosedDaysMap
  });
})();