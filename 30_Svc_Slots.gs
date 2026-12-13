/**
 * 役割: 空き枠計算結果の分割キャッシュ保存・高速取得（3秒以内目標）、および最寄駅/郵便番号の直線距離計算
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_*.gs, 20_Domain_*.gs
 */
const SvcSlots = (() => {
  const CACHE_META_KEY = 'SLOTS_CACHE_META_V1';
  const CACHE_CHUNK_PREFIX = 'SLOTS_CACHE_CHUNK_V1_';
  const CACHE_TTL_SEC = 21600; // 6時間
  const CHUNK_CHAR_SIZE = 85000; // CacheServiceの1キー100KB制限内に安全に収める

  /** 現在の設定シートに基づく対象期間オブジェクトと設定値を返す */
  function getCurrentContext(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const period = UtilDate.resolveTargetPeriod(
      new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]
    );
    return {
      ss,
      cfg,
      period,
      stopAccept: Boolean(cfg[K.STOP_ACCEPT]),
      showOverlap: Boolean(cfg[K.SHOW_OVERLAP]),
      monthlyLimit: Number(cfg[K.MONTHLY_LIMIT]) || Config.RULES.MONTHLY_LIMIT_HOURS,
      provRefMap: {
        '関東': Number(cfg[K.PROV_WAGE_KANTO]) || Config.RULES.PROVISIONAL_WAGE_REF['関東'],
        '関西': Number(cfg[K.PROV_WAGE_KANSAI]) || Config.RULES.PROVISIONAL_WAGE_REF['関西']
      }
    };
  }

  /** JSON文字列を90KB未満のチャンクに分割して CacheService に保存する */
  function savePayloadToCache(payloadObj) {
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
      periodKey: payloadObj.period.matrixSheetName,
      builtAt: payloadObj.builtAt
    });
    cache.putAll(kv, CACHE_TTL_SEC);
  }

  /** CacheService から分割キャッシュを復元する（期限切れ・期変更時は null） */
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

  /** 空き枠キャッシュを強制再計算し、解析エラーシートも最新化する */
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

    const entries = RepoEntry.getAllEntries(ctx.ss);
    const built = SlotBuilder.buildAllSlots({
      period: ctx.period,
      baseInfo,
      doctorRecords: docShift.records,
      holidayMap,
      closedMap: closedRes.closedMap,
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
      cards: built.cards,
      holidayMap
    };
    savePayloadToCache(payload);

    return {
      builtAt: payload.builtAt,
      period: ctx.period,
      totalCards: built.cards.length,
      errorCount: allErrors.length
    };
  }

  /** 招待医師の診療科に合致する空き枠カードを取得する（他エリア・他科は画面に渡さない） */
  function getSlotsForDoctor(area, dept) {
    const ctx = getCurrentContext();
    let payload = loadPayloadFromCache(ctx.period.matrixSheetName);
    if (!payload) {
      rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      payload = loadPayloadFromCache(ctx.period.matrixSheetName);
    }
    const filteredCards = (payload ? payload.cards : []).filter(
      c => c.dept === dept && (!area || c.area === area || c.area === '関東' || c.area === '関西')
    );
    return {
      period: ctx.period,
      stopAccept: ctx.stopAccept,
      monthlyLimit: ctx.monthlyLimit,
      builtAt: payload ? payload.builtAt : UtilDate.nowTimestamp(),
      holidayMap: payload ? payload.holidayMap : {},
      cards: filteredCards
    };
  }

  /** 医師が入力した最寄駅または郵便番号から緯度経度を返す（入力値は保存しない・要件5.4/9） */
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