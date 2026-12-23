/**
 * 役割: 空き枠計算結果の分割キャッシュ保存・高速取得（公開対象エリア・回答期限自動ロック・除外設定連動）、および直線距離計算
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_*.gs, 15_Repo_SlotExclusions.gs, 20_Domain_*.gs
 */
const SvcSlots = (() => {
  const CACHE_META_KEY = 'SLOTS_CACHE_META_V1';
  const CACHE_CHUNK_PREFIX = 'SLOTS_CACHE_CHUNK_V1_';
  const CACHE_TTL_SEC = 21600;
  const CHUNK_CHAR_SIZE = 85000;

  function getCurrentContext(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const now = new Date();
    const period = UtilDate.resolveTargetPeriod(
      now, cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]
    );
    const rawScope = UtilText.cleanText(cfg[K.PUBLISH_SCOPE]);
    const publishScope = (rawScope === '関西' || rawScope === '関東') ? rawScope : 'すべて';
    const deadline = UtilDate.parseDeadlineInfo(cfg[K.ENTRY_DEADLINE], now);
    const manualStop = Boolean(cfg[K.STOP_ACCEPT]);
    const stopAccept = Boolean(manualStop || deadline.isExpired);

    return {
      ss,
      cfg,
      period,
      publishScope,
      deadline,
      manualStop,
      stopAccept,
      showOverlap: Boolean(cfg[K.SHOW_OVERLAP]),
      monthlyLimit: Number(cfg[K.MONTHLY_LIMIT]) || Config.RULES.MONTHLY_LIMIT_HOURS,
      provRefMap: {
        '関東': Number(cfg[K.PROV_WAGE_KANTO]) || Config.RULES.PROVISIONAL_WAGE_REF['関東'],
        '関西': Number(cfg[K.PROV_WAGE_KANSAI]) || Config.RULES.PROVISIONAL_WAGE_REF['関西']
      }
    };
  }

  function buildCachePeriodKey(period, publishScope) {
    return `${period.matrixSheetName}__${publishScope || 'すべて'}`;
  }

  function savePayloadToCache(payloadObj, publishScope) {
    const cache = CacheService.getScriptCache();
    const json = JSON.stringify(payloadObj);
    const chunks = [];
    for (let i = 0; i < json.length; i += CHUNK_CHAR_SIZE) {
      chunks.push(json.slice(i, i + CHUNK_CHAR_SIZE));
    }
    const kv = {};
    chunks.forEach((c, idx) => { kv[`${CACHE_CHUNK_PREFIX}${idx}`] = c; });
    kv[CACHE_META_KEY] = JSON.stringify({
      chunkCount: chunks.length,
      periodKey: buildCachePeriodKey(payloadObj.period, publishScope),
      builtAt: payloadObj.builtAt
    });
    cache.putAll(kv, CACHE_TTL_SEC);
  }

  function loadPayloadFromCache(expectedPeriodKey) {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(CACHE_META_KEY);
    if (!metaRaw) return null;
    try {
      const meta = JSON.parse(metaRaw);
      if (expectedPeriodKey && meta.periodKey !== expectedPeriodKey) return null;
      const keys = [];
      for (let i = 0; i < meta.chunkCount; i++) keys.push(`${CACHE_CHUNK_PREFIX}${i}`);
      const got = cache.getAll(keys);
      let joined = '';
      for (let i = 0; i < meta.chunkCount; i++) {
        const part = got[`${CACHE_CHUNK_PREFIX}${i}`];
        if (part === undefined || part === null) return null;
        joined += part;
      }
      return JSON.parse(joined);
    } catch (e) {
      return null;
    }
  }

  function rebuildSlotsCache(optionsOpt) {
    const opts = optionsOpt || {};
    const ctx = getCurrentContext();
    const allErrors = [];

    if (opts.refreshHolidays) {
      const hRes = RepoCalendar.refreshHolidaysFromCabinetOffice(ctx.ss);
      if (hRes.warning) {
        allErrors.push({ category: '祝日取得警告', sourceSheet: '内閣府CSV', target: '-', message: hRes.warning, snippet: '' });
      }
    }

    let baseInfo = RepoMaster.loadBases(ctx.ss);
    if (opts.refreshCoords) {
      RepoMaster.syncBaseCoordinates(baseInfo.bases, ctx.ss);
      baseInfo = RepoMaster.loadBases(ctx.ss);
    }

    const { map: holidayMap, warning: holWarn } = RepoCalendar.getHolidayMap(ctx.period, ctx.ss);
    if (holWarn) {
      allErrors.push({ category: '祝日警告', sourceSheet: '祝日', target: '-', message: holWarn, snippet: '' });
    }

    const wageTable = RepoMaster.loadWageTable(ctx.period, baseInfo, ctx.ss);
    if (wageTable.warning) {
      allErrors.push({ category: '時給マスタ参照注意', sourceSheet: wageTable.sheetName || '時給', target: '-', message: wageTable.warning, snippet: '' });
    }

    const closedRes = RepoCalendar.loadClosedDaysMap(ctx.period, baseInfo, ctx.ss);
    (closedRes.warnings || []).forEach(w =>
      allErrors.push({ category: '休館日警告', sourceSheet: '休館日', target: '-', message: w, snippet: '' })
    );
    (closedRes.unmatchedRows || []).forEach(u =>
      allErrors.push({ category: '休館日拠点未一致', sourceSheet: u.sheetName, target: `${u.rowNumber}行目(${u.ymd})`, message: `拠点名「${u.rawBase}」が拠点マスタに見つかりません`, snippet: '' })
    );

    const docShift = RepoDoctor.loadDoctorShiftRecords(ctx.period, ctx.ss);
    (docShift.warnings || []).forEach(w =>
      allErrors.push({ category: '医師情報読込警告', sourceSheet: '医師情報', target: '-', message: w, snippet: '' })
    );

    const excludedMap = (typeof RepoSlotExclusions !== 'undefined' && typeof RepoSlotExclusions.loadActiveExcludedMap === 'function')
      ? RepoSlotExclusions.loadActiveExcludedMap(ctx.period, baseInfo, holidayMap, ctx.ss)
      : {};

    const entries = RepoEntry.getAllEntries(ctx.ss);
    const built = SlotBuilder.buildAllSlots({
      period: ctx.period,
      baseInfo,
      doctorRecords: docShift.records,
      holidayMap,
      closedMap: closedRes.closedMap,
      excludedMap,
      publishScope: ctx.publishScope,
      entries,
      provRefMap: ctx.provRefMap,
      wageTable,
      showOverlap: ctx.showOverlap
    });

    built.parseErrors.forEach(e => allErrors.push(e));
    RepoEntry.replaceParseErrors(allErrors, ctx.ss);

    const payload = {
      builtAt: UtilDate.nowTimestamp(),
      period: ctx.period,
      publishScope: ctx.publishScope,
      cards: built.cards,
      holidayMap
    };
    savePayloadToCache(payload, ctx.publishScope);

    return {
      builtAt: payload.builtAt,
      period: ctx.period,
      publishScope: ctx.publishScope,
      totalCards: built.cards.length,
      errorCount: allErrors.length
    };
  }

  function getSlotsForDoctor(area, dept) {
    const ctx = getCurrentContext();
    const cacheKey = buildCachePeriodKey(ctx.period, ctx.publishScope);
    let payload = loadPayloadFromCache(cacheKey);
    if (!payload) {
      rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      payload = loadPayloadFromCache(cacheKey);
    }
    const filteredCards = (payload ? payload.cards : []).filter(c => {
      if (c.dept !== dept) return false;
      if (ctx.publishScope === '関西' && c.area !== '関西') return false;
      if (ctx.publishScope === '関東' && c.area !== '関東') return false;
      return (!area || c.area === area || c.area === '関東' || c.area === '関西');
    });
    return {
      period: ctx.period,
      publishScope: ctx.publishScope,
      deadline: ctx.deadline,
      manualStop: ctx.manualStop,
      stopAccept: ctx.stopAccept,
      monthlyLimit: ctx.monthlyLimit,
      builtAt: payload ? payload.builtAt : UtilDate.nowTimestamp(),
      holidayMap: payload ? payload.holidayMap : {},
      cards: filteredCards
    };
  }

  function geocodeTransientQuery(queryText) {
    const q = UtilText.cleanText(queryText);
    if (!q) throw new Error('最寄駅名または郵便番号を入力してください。');
    const searchStr = /^\d{3}-?\d{4}$/.test(q) ? `日本 〒${q}` : `日本 ${q}`;
    const geo = Maps.newGeocoder().setLanguage('ja').setRegion('jp').geocode(searchStr);
    if (!geo || geo.status !== 'OK' || !geo.results || geo.results.length === 0) {
      throw new Error(`「${q}」の位置情報を特定できませんでした。駅名（例：新宿駅）または郵便番号をご確認ください。`);
    }
    const loc = geo.results[0].geometry.location;
    return { lat: loc.lat, lng: loc.lng, label: q };
  }

  return Object.freeze({
    getCurrentContext,
    rebuildSlotsCache,
    getSlotsForDoctor,
    geocodeTransientQuery
  });
})();