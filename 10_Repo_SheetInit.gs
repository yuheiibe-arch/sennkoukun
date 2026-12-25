/**
 * 役割: 全シート自動生成、設定シートのエリア別回答期限・受付停止項目シード・自動補完、外部マスタ同期、接続診断
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 02_SheetResolver.gs
 */
const RepoSheetInit = (() => {
  const DEADLINE_DESC = '例: 2027/01/20 23:59（共通の回答期限。エリア別が空欄のときに適用）';
  const DEADLINE_KANTO_DESC = '例: 2027/02/10 23:59（関東エリア専用の回答期限。空欄なら共通期限を使用）';
  const DEADLINE_KANSAI_DESC = '例: 2027/01/31 18:00（関西エリア専用の回答期限。空欄なら共通期限を使用）';

  function ensureSheetWithHeaders(ss, sheetName, headers, headerBg) {
    let sh = ss.getSheetByName(sheetName);
    if (!sh) sh = ss.insertSheet(sheetName);
    if (sh.getLastRow() === 0 && headers && headers.length > 0) {
      sh.getRange(1, 1, 1, headers.length)
        .setValues([headers])
        .setFontWeight('bold')
        .setBackground(headerBg || '#E8F0FE');
      sh.setFrozenRows(1);
    }
    return sh;
  }

  /** 既存の設定シートに「回答期限（共通／関東／関西）」「受付停止（関東／関西）」が無ければ自動補完する */
  function ensureDeadlineSettingRow(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.SETTINGS);
    if (!sh || sh.getLastRow() < 2) return;
    const K = Config.SETTING_KEYS;

    const requiredItems = [
      { key: K.ENTRY_DEADLINE,        defVal: '',    isText: true,  isCheckbox: false, desc: DEADLINE_DESC },
      { key: K.ENTRY_DEADLINE_KANTO,  defVal: '',    isText: true,  isCheckbox: false, desc: DEADLINE_KANTO_DESC },
      { key: K.ENTRY_DEADLINE_KANSAI, defVal: '',    isText: true,  isCheckbox: false, desc: DEADLINE_KANSAI_DESC },
      { key: K.STOP_ACCEPT_KANTO,     defVal: false, isText: false, isCheckbox: true,  desc: 'ONにすると関東エリアのみ新規応募送信を停止（ロック）' },
      { key: K.STOP_ACCEPT_KANSAI,    defVal: false, isText: false, isCheckbox: true,  desc: 'ONにすると関西エリアのみ新規応募送信を停止（ロック）' }
    ];

    requiredItems.forEach(item => {
      const curKeys = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => String(r[0] || '').trim());
      if (curKeys.indexOf(item.key) !== -1) return;

      const anchorIdx = curKeys.indexOf(K.SHOW_OVERLAP);
      const targetRow = anchorIdx !== -1 ? (anchorIdx + 2) : (sh.getLastRow() + 1);
      if (anchorIdx !== -1) {
        sh.insertRowBefore(targetRow);
      }
      sh.getRange(targetRow, 1, 1, 3).setValues([[item.key, item.defVal, item.desc]]).clearDataValidations();
      const valCell = sh.getRange(targetRow, 2);
      if (item.isText) {
        valCell.setNumberFormat('@');
      } else if (item.isCheckbox) {
        valCell.insertCheckboxes();
      }
    });
  }

  function seedSettingsSheet(sh) {
    const K = Config.SETTING_KEYS;
    const U = Config.DEFAULT_URLS;
    const defaults = [
      [K.TARGET_YEAR,           '',          '空欄で実行月から自動判定（例: 2026, 2027）'],
      [K.TARGET_TERM,           '自動',      '自動 ／ 上期 ／ 下期'],
      [K.PUBLISH_SCOPE,         'すべて',    'すべて ／ 関西 ／ 関東（未公開側のエリアは医師画面で「準備中」表示）'],
      [K.FORCE_OPEN,            true,        '開発・期間外テスト時はON、本番自動スケジュール時はOFF'],
      [K.ENTRY_DEADLINE,        '',          DEADLINE_DESC],
      [K.ENTRY_DEADLINE_KANTO,  '',          DEADLINE_KANTO_DESC],
      [K.ENTRY_DEADLINE_KANSAI, '',          DEADLINE_KANSAI_DESC],
      [K.STOP_ACCEPT,           false,       'ONにすると全国（両エリア）の新規応募送信を停止'],
      [K.STOP_ACCEPT_KANTO,     false,       'ONにすると関東エリアのみ新規応募送信を停止（ロック）'],
      [K.STOP_ACCEPT_KANSAI,    false,       'ONにすると関西エリアのみ新規応募送信を停止（ロック）'],
      [K.SHOW_OVERLAP,          false,       'ONにすると医師画面に「希望者あり」を表示（初期OFF）'],
      [K.MONTHLY_LIMIT,         Config.RULES.MONTHLY_LIMIT_HOURS, '月間の確定上限時間（既定: 80）'],
      [K.PROV_WAGE_KANTO,       Config.RULES.PROVISIONAL_WAGE_REF['関東'], '年末年始・土曜祝日の昨年度実績表示（関東）'],
      [K.PROV_WAGE_KANSAI,      Config.RULES.PROVISIONAL_WAGE_REF['関西'], '年末年始・土曜祝日の昨年度実績表示（関西）'],
      [K.URL_BASE_MASTER,       U.BASE_MASTER,   '正規表現（拠点名）スプレッドシートURL'],
      [K.URL_WAGE_MASTER,       U.WAGE_MASTER,   '時給マスタURL（対象年度・期のシートを自動選択）'],
      [K.URL_DOCTOR_INFO,       U.DOCTOR_INFO,   '医師情報ファイルURL（常勤◯年度・定期非常勤◯年度を自動選択）'],
      [K.URL_DOCTOR_MASTER,     U.DOCTOR_MASTER, '医師マスタURL（氏名・メアド照合およびメアド変更反映先）'],
      [K.URL_CLOSED_DAYS,       U.CLOSED_DAYS,   '未充足報告シート（休館日）URL'],
      [K.URL_ACCESS_MASTER,     U.ACCESS_MASTER, '外部アクセス一覧シートURL（拠点アクセスシートへの自動同期元）'],
      [K.URL_CAPS_MAIL_API,     U.CAPS_MAIL_API, 'caps365.jp側メール中継WebアプリURL（Phase 3で設定）'],
      [K.MAIL_SUBJECT,          Config.DEFAULT_MAIL.SUBJECT, '結果メール件名テンプレート'],
      [K.MAIL_BODY,             Config.DEFAULT_MAIL.BODY,    '結果メール本文テンプレート']
    ];

    const lastRow = sh.getLastRow();
    const existingByKey = {};
    if (lastRow > 1) {
      sh.getRange(2, 1, lastRow - 1, 2).getValues().forEach(([k, v], idx) => {
        const key = String(k || '').trim();
        if (key) existingByKey[key] = { row: idx + 2, val: v };
      });
    }

    const toAppend = [];
    defaults.forEach(([key, defVal, desc]) => {
      const hit = existingByKey[key];
      if (!hit) {
        toAppend.push([key, defVal, desc]);
      } else if ((hit.val === '' || hit.val === null) && defVal !== '') {
        sh.getRange(hit.row, 2).setValue(defVal);
      }
    });

    if (toAppend.length > 0) {
      sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, 3).setValues(toAppend);
    }

    const allKeys = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]);
    allKeys.forEach((key, idx) => {
      const cell = sh.getRange(idx + 2, 2);
      if (key === K.TARGET_TERM) {
        cell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['自動', '上期', '下期'], true).build());
      } else if (key === K.PUBLISH_SCOPE) {
        cell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['すべて', '関西', '関東'], true).build());
      } else if ([K.FORCE_OPEN, K.STOP_ACCEPT, K.STOP_ACCEPT_KANTO, K.STOP_ACCEPT_KANSAI, K.SHOW_OVERLAP].includes(key)) {
        cell.insertCheckboxes();
      } else if ([K.ENTRY_DEADLINE, K.ENTRY_DEADLINE_KANTO, K.ENTRY_DEADLINE_KANSAI].includes(key)) {
        cell.clearDataValidations();
        cell.setNumberFormat('@');
      }
    });
    sh.setColumnWidth(1, 300);
    sh.setColumnWidth(2, 420);
    sh.setColumnWidth(3, 390);
  }

  function readSettingsMap(ss) {
    const sh = ss.getSheetByName(Config.SHEETS.SETTINGS);
    const map = {};
    if (!sh || sh.getLastRow() < 2) return map;
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
      if (k) map[String(k).trim()] = v;
    });
    return map;
  }

  function applySheetRules(ss) {
    const S = Config.SHEETS;
    const H = Config.LOCAL_HEADERS;

    const invSh = ss.getSheetByName(S.INVITED);
    if (invSh) {
      const maxR = Math.max(100, invSh.getMaxRows() - 1);
      invSh.getRange(2, 3, maxR, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(Config.RULES.AREAS, true).build()
      );
      invSh.getRange(2, 4, maxR, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(Config.RULES.DEPARTMENTS, true).build()
      );
    }

    const entSh = ss.getSheetByName(S.ENTRIES);
    if (entSh) {
      const statusCol = H.ENTRIES.indexOf('ステータス') + 1;
      const maxR = Math.max(500, entSh.getMaxRows() - 1);
      entSh.getRange(2, statusCol, maxR, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(['未処理', '確定', '見送り', '取り下げ'], true).build()
      );
      const fullRange = entSh.getRange(2, 1, maxR, H.ENTRIES.length);
      entSh.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$T2>80').setBackground('#FAD2CF').setRanges([fullRange]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($S2=TRUE, $R2="未処理")').setBackground('#FEEFC3').setRanges([fullRange]).build()
      ]);
    }

    const accSh = ss.getSheetByName(S.ACCESS);
    if (accSh) {
      accSh.setColumnWidth(1, 160);
      accSh.setColumnWidth(2, 160);
      accSh.setColumnWidth(3, 460);
      accSh.setColumnWidth(4, 260);
    }

    const stfSh = ss.getSheetByName(S.STAFF);
    if (stfSh && stfSh.getLastRow() <= 1) {
      stfSh.getRange(2, 1, 1, 2).setValues([['事務局担当', true]]);
      stfSh.getRange(2, 2, 20, 1).insertCheckboxes();
    }
  }

  function syncAccessSheetFromMasters(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const E = Config.EXTERNAL_SCHEMA;
    const accSh = ensureSheetWithHeaders(ss, Config.SHEETS.ACCESS, Config.LOCAL_HEADERS.ACCESS, '#E8F0FE');

    const baseRes = SheetResolver.resolveGeneralMaster(cfg[K.URL_BASE_MASTER], E.BASE_MASTER);
    if (!baseRes.ok) {
      return { ok: false, message: `拠点マスタ読込失敗: ${baseRes.reason}` };
    }

    const bVals = baseRes.sheet.getDataRange().getDisplayValues();
    const bCol = baseRes.layout.colMap;
    const varCols = baseRes.layout.multiColMap.variants || [];
    const canonicalList = [];
    const variantToCanonical = {};

    for (let r = baseRes.layout.headerRowIndex + 1; r < bVals.length; r++) {
      const row = bVals[r];
      const canonical = UtilText.cleanText(row[bCol.canonical]);
      if (!canonical || Config.RULES.EXCLUDED_BASES.includes(canonical)) continue;
      if (!canonicalList.includes(canonical)) canonicalList.push(canonical);

      variantToCanonical[UtilText.normalizeKey(canonical)] = canonical;
      varCols.forEach(cIdx => {
        const vNorm = UtilText.normalizeKey(row[cIdx]);
        if (vNorm) variantToCanonical[vNorm] = canonical;
        const stripped = UtilText.cleanText(row[cIdx])
          .replace(/^\d+\./, '')
          .replace(/\([A-Za-z0-9]+\)$/, '');
        const sNorm = UtilText.normalizeKey(stripped);
        if (sNorm) variantToCanonical[sNorm] = canonical;
      });
    }

    const extUrlByCanonical = {};
    const urlOwners = {};
    const accRes = SheetResolver.resolveGeneralMaster(cfg[K.URL_ACCESS_MASTER], E.ACCESS_MASTER);
    if (accRes.ok) {
      const aVals = accRes.sheet.getDataRange().getDisplayValues();
      const aCol = accRes.layout.colMap;
      for (let r = accRes.layout.headerRowIndex + 1; r < aVals.length; r++) {
        const rawName = UtilText.cleanText(aVals[r][aCol.baseName]);
        const cleanUrl = UtilText.cleanAccessUrl(aVals[r][aCol.accessUrl]);
        if (!rawName) continue;
        const canonical = variantToCanonical[UtilText.normalizeKey(rawName)] || rawName;
        if (cleanUrl) {
          extUrlByCanonical[canonical] = cleanUrl;
          if (!urlOwners[cleanUrl]) urlOwners[cleanUrl] = [];
          if (!urlOwners[cleanUrl].includes(canonical)) urlOwners[cleanUrl].push(canonical);
        }
      }
    }

    const existingMap = {};
    if (accSh.getLastRow() > 1) {
      accSh.getRange(2, 1, accSh.getLastRow() - 1, 4).getDisplayValues().forEach(([name, kana, url, memo]) => {
        const c = UtilText.cleanText(name);
        if (c) existingMap[c] = { kana: UtilText.cleanText(kana), url: UtilText.cleanAccessUrl(url), memo: UtilText.cleanText(memo) };
      });
    }

    let addedCount = 0;
    let urlUpdatedCount = 0;
    const mergedRows = canonicalList.map(canonical => {
      const cur = existingMap[canonical];
      if (!cur) addedCount++;
      const extUrl = extUrlByCanonical[canonical] || '';
      const owners = extUrl ? (urlOwners[extUrl] || []) : [];
      const isDupUrl = owners.length > 1;

      let finalUrl = (cur && cur.url) ? cur.url : (isDupUrl ? '' : extUrl);
      if ((!cur || !cur.url) && finalUrl) urlUpdatedCount++;

      let finalMemo = (cur && cur.memo) ? cur.memo : '';
      if (isDupUrl && (!cur || !cur.url)) {
        finalMemo = `⚠️外部シートでURL重複(${owners.join('・')})のため要確認`;
      }
      return [canonical, cur ? cur.kana : '', finalUrl, finalMemo];
    });

    if (accSh.getLastRow() > 1) {
      accSh.getRange(2, 1, accSh.getLastRow() - 1, 4).clearContent();
    }
    if (mergedRows.length > 0) {
      accSh.getRange(2, 1, mergedRows.length, 4).setValues(mergedRows);
    }

    return {
      ok: true,
      total: mergedRows.length,
      addedCount,
      urlUpdatedCount,
      extSheetUsed: accRes.ok ? accRes.sheetName : '未接続（拠点マスタのみ同期）'
    };
  }

  function ensureMatrixTemplateSheet(ss, period) {
    let sh = ss.getSheetByName(period.matrixSheetName);
    if (sh && sh.getLastRow() >= 6) return sh;
    if (!sh) sh = ss.insertSheet(period.matrixSheetName);
    sh.clear();

    const headerRows = [
      ['', 'エリア',   '（転記実行時に招待医師が横に並びます）'],
      ['', '勤務地',   ''],
      ['', '診療科',   ''],
      ['', '医籍番号', ''],
      ['日付', '曜日／氏名', '']
    ];
    const dateRows = UtilDate.enumerateDates(period.startYmd, period.endYmd).map(ymd => {
      const meta = UtilDate.getDayMeta(ymd);
      return [UtilDate.toSlashYmd(ymd), `(${meta.dowJa})`, ''];
    });
    const allRows = headerRows.concat(dateRows);
    sh.getRange(1, 1, allRows.length, 3).setValues(allRows);
    sh.getRange(1, 1, 5, 3).setBackground('#E8F0FE').setFontWeight('bold');
    sh.setFrozenRows(5);
    sh.setFrozenColumns(2);
    sh.setColumnWidth(1, 105);
    sh.setColumnWidth(2, 95);
    return sh;
  }

  function setupAllSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const S = Config.SHEETS;
    const H = Config.LOCAL_HEADERS;

    const setSh = ensureSheetWithHeaders(ss, S.SETTINGS, H.SETTINGS, '#D2E3FC');
    seedSettingsSheet(setSh);
    ensureDeadlineSettingRow(ss);
    [S.INVITED, S.ENTRIES, S.MONTHLY, S.ACCESS, S.STAFF].forEach(k =>
      ensureSheetWithHeaders(ss, k, H[Object.keys(S).find(key => S[key] === k)], '#E8F0FE')
    );
    [S.HOLIDAYS, S.COORDS, S.LOGS].forEach(k =>
      ensureSheetWithHeaders(ss, k, H[Object.keys(S).find(key => S[key] === k)], '#F1F3F4')
    );
    ensureSheetWithHeaders(ss, S.ERRORS, H.ERRORS, '#FCE8E6');
    if (S.EXCLUSIONS && H.EXCLUSIONS) {
      ensureSheetWithHeaders(ss, S.EXCLUSIONS, H.EXCLUSIONS, '#FCE8E6');
    }

    applySheetRules(ss);
    const syncRes = syncAccessSheetFromMasters(ss);

    const cfg = readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const period = UtilDate.resolveTargetPeriod(new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]);
    ensureMatrixTemplateSheet(ss, period);

    const defaultSh = ss.getSheetByName('シート1');
    if (defaultSh && defaultSh.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(defaultSh);
    }
    return { period, syncRes };
  }

  function diagnoseExternalMasters() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const E = Config.EXTERNAL_SCHEMA;
    const period = UtilDate.resolveTargetPeriod(new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]);
    const checks = [
      { label: '拠点マスタ', res: SheetResolver.resolveGeneralMaster(cfg[K.URL_BASE_MASTER], E.BASE_MASTER) },
      { label: `時給マスタ(${period.fiscalYear}${period.term})`, res: SheetResolver.resolvePeriodMaster(cfg[K.URL_WAGE_MASTER], 'WAGE_MASTER', period.fiscalYear, period.term, E.WAGE_MASTER) },
      { label: `医師情報_常勤(${period.fiscalYear}年度)`, res: SheetResolver.resolvePeriodMaster(cfg[K.URL_DOCTOR_INFO], 'DOCTOR_FULLTIME', period.fiscalYear, period.term, E.DOCTOR_INFO) },
      { label: `医師情報_定期非常勤(${period.fiscalYear}年度)`, res: SheetResolver.resolvePeriodMaster(cfg[K.URL_DOCTOR_INFO], 'DOCTOR_PARTTIME', period.fiscalYear, period.term, E.DOCTOR_INFO) },
      { label: '医師マスタ', res: SheetResolver.resolveGeneralMaster(cfg[K.URL_DOCTOR_MASTER], E.DOCTOR_MASTER) },
      { label: '未充足報告(休館日)', res: SheetResolver.resolveGeneralMaster(cfg[K.URL_CLOSED_DAYS], E.CLOSED_DAYS) },
      { label: '外部アクセス一覧', res: SheetResolver.resolveGeneralMaster(cfg[K.URL_ACCESS_MASTER], E.ACCESS_MASTER) }
    ];
    return {
      period,
      lines: checks.map(c => c.res.ok
        ? `✅ ${c.label}: シート「${c.res.sheetName}」(見出し${c.res.layout.headerRowIndex + 1}行目)`
        : `⚠️ ${c.label}: ${c.res.reason}`)
    };
  }

  return Object.freeze({
    ensureSheetWithHeaders,
    ensureDeadlineSettingRow,
    readSettingsMap,
    syncAccessSheetFromMasters,
    ensureMatrixTemplateSheet,
    setupAllSheets,
    diagnoseExternalMasters
  });
})();