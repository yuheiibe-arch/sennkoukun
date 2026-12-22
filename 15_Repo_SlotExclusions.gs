/**
 * 役割: 「募集除外設定」シートのCRUD、公開対象エリア設定の読み書き、および日別除外時間マップ展開
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs
 */
const RepoSlotExclusions = (() => {
  function normalizeScope(raw) {
    const s = UtilText.cleanText(raw);
    return (s === '関西' || s === '関東') ? s : 'すべて';
  }

  function setSettingValue(ss, keyName, value, descOpt) {
    const sh = RepoSheetInit.ensureSheetWithHeaders(ss, Config.SHEETS.SETTINGS, Config.LOCAL_HEADERS.SETTINGS, '#D2E3FC');
    const lastRow = sh.getLastRow();
    if (lastRow >= 2) {
      const keys = sh.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0] || '').trim() === keyName) {
          sh.getRange(i + 2, 2).setValue(value);
          return;
        }
      }
    }
    sh.appendRow([keyName, value, descOpt || '']);
  }

  function getPublishScope(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    return normalizeScope(cfg[Config.SETTING_KEYS.PUBLISH_SCOPE]);
  }

  function setPublishScope(ssOpt, scopeRaw) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const scope = normalizeScope(scopeRaw);
    setSettingValue(ss, Config.SETTING_KEYS.PUBLISH_SCOPE, scope, 'すべて ／ 関西 ／ 関東（公開エリア制限）');
    return scope;
  }

  function buildPatternRuleId(baseKey, dow, weeks, dayType, months, startHour, endHour) {
    const wkStr = (Array.isArray(weeks) && weeks.length > 0)
      ? Array.from(new Set(weeks.map(Number))).sort((a, b) => a - b).join(',')
      : '1,2,3,4,5';
    const moStr = (Array.isArray(months) && months.length > 0)
      ? Array.from(new Set(months)).sort().join(',')
      : 'ALL';
    return `PAT__${baseKey}__${dow}__${wkStr}__${dayType || 'REG'}__${moStr}__${startHour}-${endHour}`;
  }

  function buildDateRuleId(baseKey, ymd, startHour, endHour) {
    return `DATE__${baseKey}__${ymd}__${startHour}-${endHour}`;
  }

  function loadExclusionRules(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.EXCLUSIONS);
    if (!sh || sh.getLastRow() < 2) return [];

    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(UtilText.cleanText);
    const idx = name => headers.indexOf(name);
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();

    const rules = [];
    vals.forEach(row => {
      const ruleId = UtilText.cleanText(row[idx('除外ID')]);
      const baseKey = UtilText.cleanText(row[idx('拠点キー')]);
      if (!ruleId || !baseKey) return;

      const enabledRaw = row[idx('有効')];
      const enabled = !(enabledRaw === false || String(enabledRaw).toUpperCase() === 'FALSE');
      const ruleType = UtilText.cleanText(row[idx('種別')]) === 'DATE' ? 'DATE' : 'PATTERN';
      const dowRaw = UtilText.cleanText(row[idx('曜日')]);
      const weeksStr = UtilText.cleanText(row[idx('対象週')]);
      const monthsStr = UtilText.cleanText(row[idx('対象月')]);
      const startHour = Number(row[idx('開始')] || 0);
      const endHour = Number(row[idx('終了')] || 0);
      if (endHour <= startHour) return;

      rules.push({
        ruleId,
        enabled,
        area: UtilText.cleanText(row[idx('エリア')]),
        baseKey,
        baseName: UtilText.cleanText(row[idx('拠点')]),
        dept: UtilText.cleanText(row[idx('診療科')]) || '小児科',
        ruleType,
        dow: dowRaw === '' || isNaN(Number(dowRaw)) ? -1 : Number(dowRaw),
        weeks: weeksStr ? weeksStr.split(',').map(Number).filter(n => n >= 1 && n <= 5) : [1, 2, 3, 4, 5],
        dayType: UtilText.cleanText(row[idx('日区分')]) || 'REG',
        months: (monthsStr && monthsStr !== 'ALL') ? monthsStr.split(',').map(s => s.trim()).filter(Boolean) : [],
        ymd: UtilDate.toYmd(row[idx('個別日付')]),
        startHour,
        endHour,
        memo: UtilText.cleanText(row[idx('除外メモ')]),
        updatedAt: UtilText.cleanText(row[idx('更新日時')]),
        updatedBy: UtilText.cleanText(row[idx('更新者')])
      });
    });
    return rules;
  }

  function saveExclusionRulesScoped(ssOpt, scopeAreaRaw, incomingRules, staffNameOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const scopeArea = normalizeScope(scopeAreaRaw);
    const headers = Config.LOCAL_HEADERS.EXCLUSIONS;
    const sh = RepoSheetInit.ensureSheetWithHeaders(ss, Config.SHEETS.EXCLUSIONS, headers, '#FCE8E6');
    const nowStr = UtilDate.nowTimestamp();
    const updater = UtilText.cleanText(staffNameOpt) || '管理者';

    const preserved = loadExclusionRules(ss).filter(r =>
      scopeArea !== 'すべて' && r.area && r.area !== scopeArea
    );

    const seenIds = new Set();
    const normalizedIncoming = [];
    (incomingRules || []).forEach(r => {
      if (!r || !r.baseKey || r.enabled === false) return;
      const startH = Number(r.startHour);
      const endH = Number(r.endHour);
      if (isNaN(startH) || isNaN(endH) || endH <= startH) return;

      const ruleType = r.ruleType === 'DATE' ? 'DATE' : 'PATTERN';
      const ymd = ruleType === 'DATE' ? UtilDate.toYmd(r.ymd) : '';
      if (ruleType === 'DATE' && !ymd) return;

      const weeks = Array.isArray(r.weeks) && r.weeks.length > 0
        ? Array.from(new Set(r.weeks.map(Number))).sort((a, b) => a - b)
        : [1, 2, 3, 4, 5];
      const months = Array.isArray(r.months) ? r.months.filter(Boolean).sort() : [];
      const dayType = UtilText.cleanText(r.dayType) || 'REG';
      const dow = Number(r.dow);
      const ruleId = r.ruleId || (ruleType === 'DATE'
        ? buildDateRuleId(r.baseKey, ymd, startH, endH)
        : buildPatternRuleId(r.baseKey, dow, weeks, dayType, months, startH, endH));

      if (seenIds.has(ruleId)) return;
      seenIds.add(ruleId);

      normalizedIncoming.push({
        ruleId, enabled: true,
        area: UtilText.cleanText(r.area), baseKey: UtilText.cleanText(r.baseKey),
        baseName: UtilText.cleanText(r.baseName), dept: UtilText.cleanText(r.dept) || '小児科',
        ruleType, dow: ruleType === 'DATE' ? -1 : dow,
        weeks: ruleType === 'DATE' ? [] : weeks,
        dayType: ruleType === 'DATE' ? 'DATE' : dayType,
        months: ruleType === 'DATE' ? [] : months,
        ymd, startHour: startH, endHour: endH,
        memo: UtilText.cleanText(r.memo), updatedAt: nowStr, updatedBy: updater
      });
    });

    const merged = preserved.concat(normalizedIncoming);
    const rows = merged.map(r => [
      r.ruleId, Boolean(r.enabled), r.area || '', r.baseKey, r.baseName || '', r.dept || '小児科',
      r.ruleType, r.ruleType === 'DATE' ? '' : r.dow,
      r.ruleType === 'DATE' ? '' : (r.weeks || []).join(','),
      r.dayType || 'REG',
      (r.months && r.months.length > 0) ? r.months.join(',') : 'ALL',
      r.ymd ? UtilDate.toSlashYmd(r.ymd) : '',
      r.startHour, r.endHour, r.memo || '', r.updatedAt || nowStr, r.updatedBy || updater
    ]);

    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, headers.length).clearContent();
    if (rows.length > 0) {
      sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
      sh.getRange(2, 2, rows.length, 1).insertCheckboxes();
    }
    return merged;
  }

  function doesRuleMatchDay(rule, ymd, dm, isHol) {
    if (!rule || !rule.enabled) return false;
    if (rule.ruleType === 'DATE') return rule.ymd === ymd;
    if (Number(rule.dow) !== dm.dow) return false;
    if (Array.isArray(rule.weeks) && rule.weeks.length > 0 && !rule.weeks.includes(dm.nthWeek)) return false;
    if (Array.isArray(rule.months) && rule.months.length > 0 && !rule.months.includes(dm.ym)) return false;

    const isSpecial = Boolean(isHol || dm.isYearEnd);
    if (rule.dayType === 'HOL_ONLY' && !isSpecial) return false;
    if (rule.dayType === 'REG_ONLY' && isSpecial) return false;
    return true;
  }

  function loadActiveExcludedMap(period, baseInfo, holidayMap, ssOpt) {
    const rules = loadExclusionRules(ssOpt).filter(r => r.enabled);
    const excludedMap = {};
    if (rules.length === 0 || !period || !baseInfo) return excludedMap;

    const allDates = UtilDate.enumerateDates(period.startYmd, period.endYmd);
    const rulesByBase = {};
    rules.forEach(r => {
      if (!rulesByBase[r.baseKey]) rulesByBase[r.baseKey] = [];
      rulesByBase[r.baseKey].push(r);
    });

    allDates.forEach(ymd => {
      const dm = UtilDate.getDayMeta(ymd);
      if (!dm) return;
      const isHol = Boolean(holidayMap && holidayMap[ymd]);

      Object.keys(rulesByBase).forEach(bKey => {
        rulesByBase[bKey].forEach(rule => {
          if (!doesRuleMatchDay(rule, ymd, dm, isHol)) return;
          const cellKey = `${bKey}__${ymd}`;
          if (!excludedMap[cellKey]) excludedMap[cellKey] = new Set();
          UtilDate.expandWorkHours(rule.startHour, rule.endHour).forEach(h => excludedMap[cellKey].add(h));
        });
      });
    });
    return excludedMap;
  }

  return Object.freeze({
    normalizeScope,
    setSettingValue,
    getPublishScope,
    setPublishScope,
    buildPatternRuleId,
    buildDateRuleId,
    loadExclusionRules,
    saveExclusionRulesScoped,
    loadActiveExcludedMap
  });
})();