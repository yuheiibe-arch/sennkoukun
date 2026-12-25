/**
 * 役割: 管理画面「募集枠生成・公開除外設定」および「関東／関西別の回答期限・公開範囲・受付ロック設定」の保存・設定シート同期サービス
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_*.gs,
 *       15_Repo_SlotExclusions.gs, 21_Domain_SlotPatternBuilder.gs, 30_Svc_Slots.gs
 */
const SvcSlotPublish = (() => {
  function detectSourceMode(currentUrl) {
    const clean = UtilText.cleanText(currentUrl);
    const prodId = UtilText.parseSpreadsheetUrl(Config.DEFAULT_URLS.DOCTOR_INFO).spreadsheetId;
    const migId = UtilText.parseSpreadsheetUrl(Config.DEFAULT_URLS.MIGRATION_2027).spreadsheetId;
    const curId = UtilText.parseSpreadsheetUrl(clean).spreadsheetId;
    if (!curId || curId === prodId) return 'production';
    if (curId === migId) return 'migration';
    return 'custom';
  }

  function sourceModeLabel(mode) {
    if (mode === 'migration') return '移行シート';
    if (mode === 'production') return '本番医師情報';
    return '指定URL';
  }

  function resolveSheetsLabelForUrl(url, period) {
    const out = {};
    ['DOCTOR_FULLTIME', 'DOCTOR_PARTTIME'].forEach(kind => {
      const r = SheetResolver.resolvePeriodMaster(
        url, kind, period.fiscalYear, period.term, Config.EXTERNAL_SCHEMA.DOCTOR_INFO
      );
      out[kind] = r.ok ? r.sheetName : `⚠️未検出（${r.reason}）`;
    });
    return out;
  }

  function getSlotPublishInitConfig(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const ctx = SvcSlots.getCurrentContext(ss);
    const cfg = ctx.cfg;
    const K = Config.SETTING_KEYS;

    const rawYear = String(cfg[K.TARGET_YEAR] === undefined || cfg[K.TARGET_YEAR] === null ? '' : cfg[K.TARGET_YEAR]).trim();
    const rawTerm = UtilText.cleanText(cfg[K.TARGET_TERM]) || '自動';
    const publishScope = ctx.publishScope;
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ss);

    const autoPeriod = UtilDate.resolveTargetPeriod(new Date(), '', '自動', true);
    const savedExclusions = RepoSlotExclusions.loadExclusionRules(ss).filter(r => r.enabled);

    return {
      ok: true,
      rawTargetYear: rawYear,
      rawTargetTerm: rawTerm,
      currentPeriod: ctx.period,
      autoPeriod,
      publishScope,
      deadline: ctx.deadline,
      commonDeadline: ctx.commonDeadline,
      manualStop: ctx.manualStop,
      stopAccept: ctx.stopAccept,
      areaStates: ctx.areaStates,
      doctorInfoUrl: urls.defaultUrl,
      kantoDoctorUrl: urls.kantoUrl,
      kansaiDoctorUrl: urls.kansaiUrl,
      sourceMode: detectSourceMode(urls.defaultUrl),
      kantoSourceMode: detectSourceMode(urls.kantoUrl),
      kansaiSourceMode: detectSourceMode(urls.kansaiUrl),
      sameSource: urls.sameSource,
      productionUrl: Config.DEFAULT_URLS.DOCTOR_INFO,
      migrationUrl: Config.DEFAULT_URLS.MIGRATION_2027,
      activeExclusionCount: savedExclusions.length
    };
  }

  function writeTextSettingCell(ss, keyName, textVal, descText) {
    const sh = ss.getSheetByName(Config.SHEETS.SETTINGS);
    if (sh && sh.getLastRow() >= 2) {
      const keys = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => String(r[0] || '').trim());
      const idx = keys.indexOf(keyName);
      if (idx !== -1) {
        const cell = sh.getRange(idx + 2, 2);
        cell.clearDataValidations();
        cell.setNumberFormat('@');
        cell.setValue(textVal);
        return;
      }
    }
    RepoSlotExclusions.setSettingValue(ss, keyName, textVal, descText);
  }

  function parseOrFormatDeadlineField(rawInput, labelName) {
    const clean = UtilText.cleanText(rawInput);
    if (!clean) return '';
    const parsed = UtilDate.parseDeadlineInfo(clean, new Date());
    if (!parsed.hasDeadline) {
      throw new Error(`${labelName}の日時形式が正しくありません（例: 2027/01/31 18:00）。`);
    }
    return parsed.ymdHm;
  }

  /**
   * 管理ワークベンチから公開対象エリア（準備中切替）・関東／関西それぞれの回答期限と受付停止を更新し、「設定」シートへ即時同期する
   */
  function updateEntryDeadlineAndLock(payload, ssOpt) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
      RepoSheetInit.ensureDeadlineSettingRow(ss);
      const K = Config.SETTING_KEYS;
      const p = payload || {};

      const prevScope = RepoSlotExclusions.getPublishScope(ss);
      if (p.publishScope !== undefined) {
        RepoSlotExclusions.setPublishScope(ss, p.publishScope);
      }

      if (p.deadlineInput !== undefined) {
        const fmt = parseOrFormatDeadlineField(p.deadlineInput, '共通回答期限');
        writeTextSettingCell(ss, K.ENTRY_DEADLINE, fmt, '例: 2027/01/20 23:59（共通の回答期限）');
      }
      if (p.kantoDeadlineInput !== undefined) {
        const fmtKt = parseOrFormatDeadlineField(p.kantoDeadlineInput, '関東エリア回答期限');
        writeTextSettingCell(ss, K.ENTRY_DEADLINE_KANTO, fmtKt, '例: 2027/02/10 23:59（関東エリア専用の回答期限）');
      }
      if (p.kansaiDeadlineInput !== undefined) {
        const fmtKs = parseOrFormatDeadlineField(p.kansaiDeadlineInput, '関西エリア回答期限');
        writeTextSettingCell(ss, K.ENTRY_DEADLINE_KANSAI, fmtKs, '例: 2027/01/31 18:00（関西エリア専用の回答期限）');
      }

      if (p.manualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT, Boolean(p.manualStop), 'ONにすると全国（両エリア）の新規応募送信を停止');
      }
      if (p.kantoManualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT_KANTO, Boolean(p.kantoManualStop), 'ONにすると関東エリアのみ新規応募送信を停止');
      }
      if (p.kansaiManualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT_KANSAI, Boolean(p.kansaiManualStop), 'ONにすると関西エリアのみ新規応募送信を停止');
      }

      const nextScope = RepoSlotExclusions.getPublishScope(ss);
      if (prevScope !== nextScope) {
        SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      }

      const ctx = SvcSlots.getCurrentContext(ss);
      return {
        ok: true,
        publishScope: ctx.publishScope,
        deadline: ctx.deadline,
        commonDeadline: ctx.commonDeadline,
        manualStop: ctx.manualStop,
        stopAccept: ctx.stopAccept,
        areaStates: ctx.areaStates
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function getSlotPublishPreview(scopeAreaRaw, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const ctx = SvcSlots.getCurrentContext(ss);
    const period = ctx.period;
    const scopeArea = RepoSlotExclusions.normalizeScope(scopeAreaRaw || 'すべて');
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ss);

    const activeUrlForScope = scopeArea === '関西'
      ? urls.kansaiUrl
      : (scopeArea === '関東' ? urls.kantoUrl : urls.defaultUrl);

    let resolvedSheets;
    if (scopeArea === 'すべて' && !urls.sameSource) {
      const kt = resolveSheetsLabelForUrl(urls.kantoUrl, period);
      const ks = resolveSheetsLabelForUrl(urls.kansaiUrl, period);
      resolvedSheets = {
        DOCTOR_FULLTIME: `関東:${kt.DOCTOR_FULLTIME} ／ 関西:${ks.DOCTOR_FULLTIME}`,
        DOCTOR_PARTTIME: `関東:${kt.DOCTOR_PARTTIME} ／ 関西:${ks.DOCTOR_PARTTIME}`
      };
    } else {
      resolvedSheets = resolveSheetsLabelForUrl(activeUrlForScope, period);
    }

    const baseInfo = RepoMaster.loadBases(ss);
    const { map: holidayMap, warning: holWarn } = RepoCalendar.getHolidayMap(period, ss);
    const closedRes = RepoCalendar.loadClosedDaysMap(period, baseInfo, ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(
      period,
      ss,
      scopeArea === 'すべて' ? {} : { scopeArea }
    );
    const entries = RepoEntry.getAllEntries(ss);
    const savedRules = RepoSlotExclusions.loadExclusionRules(ss);

    const warnings = []
      .concat(holWarn ? [holWarn] : [])
      .concat(closedRes.warnings || [])
      .concat(docShift.warnings || []);

    const targetBases = baseInfo.bases.filter(b =>
      scopeArea === 'すべて' ? true : b.area === scopeArea
    );

    const built = DomainSlotPatternBuilder.buildPatternsForBases({
      period,
      targetBases,
      baseInfo,
      doctorRecords: docShift.records,
      holidayMap,
      closedMap: closedRes.closedMap,
      entries,
      savedRules,
      scopeArea
    });

    const rawYear = String(ctx.cfg[Config.SETTING_KEYS.TARGET_YEAR] || '').trim();
    const rawTerm = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.TARGET_TERM]) || '自動';

    return {
      ok: true,
      period,
      rawTargetYear: rawYear,
      rawTargetTerm: rawTerm,
      publishScope: RepoSlotExclusions.getPublishScope(ss),
      previewScope: scopeArea,
      sourceMode: detectSourceMode(activeUrlForScope),
      kantoSourceMode: detectSourceMode(urls.kantoUrl),
      kansaiSourceMode: detectSourceMode(urls.kansaiUrl),
      kantoDoctorUrl: urls.kantoUrl,
      kansaiDoctorUrl: urls.kansaiUrl,
      sameSource: urls.sameSource,
      areaSourceSummary: urls.sameSource
        ? `全国共通：${sourceModeLabel(detectSourceMode(urls.kantoUrl))}`
        : `関東：${sourceModeLabel(detectSourceMode(urls.kantoUrl))} ／ 関西：${sourceModeLabel(detectSourceMode(urls.kansaiUrl))}`,
      doctorInfoUrl: activeUrlForScope,
      productionUrl: Config.DEFAULT_URLS.DOCTOR_INFO,
      migrationUrl: Config.DEFAULT_URLS.MIGRATION_2027,
      resolvedSheets,
      bases: targetBases.map(b => ({
        baseKey: b.baseKey, baseName: b.canonical, displayName: b.displayName,
        dept: b.dept, area: b.area, pref: b.pref
      })),
      patterns: built.patterns,
      extraSavedRules: built.extraSavedRules,
      warnings,
      parseErrors: built.parseErrors.slice(0, 50)
    };
  }

  function updatePeriodAndSourceSettings(payload, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const K = Config.SETTING_KEYS;
    const scope = RepoSlotExclusions.normalizeScope(payload && payload.previewScope);

    if (payload && payload.targetYear !== undefined) {
      const yr = String(payload.targetYear || '').trim();
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_YEAR, yr ? Number(yr) : '');
    }
    if (payload && payload.targetTerm !== undefined) {
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_TERM, UtilText.cleanText(payload.targetTerm) || '自動');
    }

    if (payload && payload.doctorInfoUrl !== undefined) {
      const u = UtilText.cleanText(payload.doctorInfoUrl);
      if (u) {
        const curUrls = RepoDoctor.getDoctorInfoUrlsByArea(ss);
        if (scope === '関西') {
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANTO, curUrls.kantoUrl, '関東エリアの医師情報参照元URL');
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANSAI, u, '関西エリアの医師情報参照元URL');
        } else if (scope === '関東') {
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANSAI, curUrls.kansaiUrl, '関西エリアの医師情報参照元URL');
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANTO, u, '関東エリアの医師情報参照元URL');
        } else {
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO, u);
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANTO, u, '関東エリアの医師情報参照元URL');
          RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO_KANSAI, u, '関西エリアの医師情報参照元URL');
        }
      }
    }

    if (payload && payload.forceOpen !== undefined) {
      RepoSlotExclusions.setSettingValue(ss, K.FORCE_OPEN, Boolean(payload.forceOpen));
    }
    return getSlotPublishPreview(scope, ss);
  }

  function saveExclusionsAndPublish(payload, ssOpt) {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
      const previewScope = RepoSlotExclusions.normalizeScope(payload && payload.previewScope);
      const publishScope = RepoSlotExclusions.setPublishScope(ss, payload && payload.publishScope);
      const staffName = UtilText.cleanText(payload && payload.staffName) || '管理者';

      const savedRules = RepoSlotExclusions.saveExclusionRulesScoped(
        ss, previewScope, (payload && payload.rules) || [], staffName
      );

      const cacheRes = SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      let boardRes = null;
      if (!payload || payload.updateBoard !== false) {
        boardRes = RepoRecruitmentBoard.generateRecruitmentBoard(ss, { scopeArea: previewScope });
      }

      return {
        ok: true,
        publishScope,
        previewScope,
        activeExclusionCount: savedRules.filter(r => r.enabled).length,
        totalCards: cacheRes.totalCards,
        builtAt: cacheRes.builtAt,
        boardRes
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    getSlotPublishInitConfig,
    updateEntryDeadlineAndLock,
    getSlotPublishPreview,
    updatePeriodAndSourceSettings,
    saveExclusionsAndPublish
  });
})();