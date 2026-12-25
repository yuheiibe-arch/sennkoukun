/**
 * 役割: 空き枠計算結果の分割キャッシュ保存・高速取得（関東/関西の独立した公開・準備中・回答期限・受付停止制御）、および直線距離計算
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_*.gs, 15_Repo_SlotExclusions.gs, 20_Domain_*.gs
 */
const SvcSlots = (() => {
  const CACHE_META_KEY = 'SLOTS_CACHE_META_V1';
  const CACHE_CHUNK_PREFIX = 'SLOTS_CACHE_CHUNK_V1_';
  const CACHE_TTL_SEC = 21600;
  const CHUNK_CHAR_SIZE = 85000;

  function normalizeDoctorArea(areaRaw) {
    const s = UtilText.cleanText(areaRaw);
    if (s === '関西' || /^(大阪|兵庫|京都|奈良|滋賀|和歌山)/.test(s)) return '関西';
    if (s === '関東' || /^(東京|神奈川|埼玉|千葉|茨城|栃木|群馬)/.test(s)) return '関東';
    return '';
  }

  /** 指定エリア（関東／関西）の公開可否・準備中・回答期限・受付停止を独立解決する */
  function resolveAreaAccessState(cfg, areaRaw, publishScope, period, nowOpt) {
    const now = nowOpt || new Date();
    const K = Config.SETTING_KEYS;
    const area = normalizeDoctorArea(areaRaw) || '関東';
    const isKansai = area === '関西';

    const dedicatedRaw = isKansai ? cfg[K.ENTRY_DEADLINE_KANSAI] : cfg[K.ENTRY_DEADLINE_KANTO];
    const hasDedicated = dedicatedRaw !== undefined && dedicatedRaw !== null && String(dedicatedRaw).trim() !== '';
    const effectiveRawDeadline = hasDedicated ? dedicatedRaw : cfg[K.ENTRY_DEADLINE];

    const deadline = UtilDate.parseDeadlineInfo(effectiveRawDeadline, now);
    const dedicatedDeadline = UtilDate.parseDeadlineInfo(dedicatedRaw, now);

    const globalStop = Boolean(cfg[K.STOP_ACCEPT]);
    const areaManualStop = Boolean(isKansai ? cfg[K.STOP_ACCEPT_KANSAI] : cfg[K.STOP_ACCEPT_KANTO]);
    const manualStop = Boolean(globalStop || areaManualStop);

    const isAreaPublished = (publishScope === 'すべて') || (publishScope === area);
    const isPreparing = Boolean(period && period.isOpen && !isAreaPublished);
    const stopAccept = Boolean(!isAreaPublished || manualStop || deadline.isExpired);

    let lockReason = '';
    if (isPreparing) {
      lockReason = `${area}エリアの先行応募は現在準備中です。公開開始まで今しばらくお待ちください。`;
    } else if (deadline.isExpired) {
      lockReason = `${area}エリアの回答期限（${deadline.displayLabel}）を過ぎたため、新規応募の受付は終了いたしました。`;
    } else if (areaManualStop && !globalStop) {
      lockReason = `現在、${area}エリアの新規応募受付を停止（ロック）しております。`;
    } else if (globalStop) {
      lockReason = '現在、新規応募の受付を停止（ロック）しております。';
    }

    return {
      area,
      isAreaPublished,
      isPreparing,
      deadline,
      dedicatedDeadline,
      globalStop,
      areaManualStop,
      manualStop,
      stopAccept,
      lockReason
    };
  }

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

    const commonDeadline = UtilDate.parseDeadlineInfo(cfg[K.ENTRY_DEADLINE], now);
    const globalStop = Boolean(cfg[K.STOP_ACCEPT]);
    const kantoState = resolveAreaAccessState(cfg, '関東', publishScope, period, now);
    const kansaiState = resolveAreaAccessState(cfg, '関西', publishScope, period, now);

    // 未ログイン初期画面用の代表ステータス（片方のみ公開中ならその公開中エリアの状態を代表表示）
    let primaryDeadline = commonDeadline;
    let primaryStop = Boolean(globalStop || commonDeadline.isExpired);
    if (publishScope === '関西') {
      primaryDeadline = kansaiState.deadline;
      primaryStop = kansaiState.stopAccept;
    } else if (publishScope === '関東') {
      primaryDeadline = kantoState.deadline;
      primaryStop = kantoState.stopAccept;
    } else {
      primaryStop = Boolean(kantoState.stopAccept && kansaiState.stopAccept);
    }

    return {
      ss,
      cfg,
      period,
      publishScope,
      deadline: primaryDeadline,
      commonDeadline,
      manualStop: globalStop,
      stopAccept: primaryStop,
      areaStates: {
        '関東': kantoState,
        '関西': kansaiState
      },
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
    const docArea = normalizeDoctorArea(area);
    const areaAccess = docArea
      ? ctx.areaStates[docArea]
      : {
          area: '',
          isAreaPublished: true,
          isPreparing: false,
          deadline: ctx.deadline,
          manualStop: ctx.manualStop,
          stopAccept: ctx.stopAccept,
          lockReason: ''
        };

    const cacheKey = buildCachePeriodKey(ctx.period, ctx.publishScope);
    let payload = loadPayloadFromCache(cacheKey);
    if (!payload) {
      rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      payload = loadPayloadFromCache(cacheKey);
    }

    // 医師の所属エリアが未公開（準備中）の場合は他エリアのカードを混ぜず空配列を返す
    const filteredCards = areaAccess.isPreparing
      ? []
      : (payload ? payload.cards : []).filter(c => {
          if (dept && c.dept !== dept) return false;
          if (ctx.publishScope === '関西' && c.area !== '関西') return false;
          if (ctx.publishScope === '関東' && c.area !== '関東') return false;
          if (docArea && c.area !== docArea) return false;
          return true;
        });

    return {
      period: ctx.period,
      publishScope: ctx.publishScope,
      areaAccess,
      isPreparing: Boolean(areaAccess.isPreparing),
      lockReason: areaAccess.lockReason || '',
      deadline: areaAccess.deadline,
      manualStop: areaAccess.manualStop,
      stopAccept: areaAccess.stopAccept,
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
    normalizeDoctorArea,
    resolveAreaAccessState,
    getCurrentContext,
    rebuildSlotsCache,
    getSlotsForDoctor,
    geocodeTransientQuery
  });
})();