/**
 * 役割: 管理画面「募集枠・公開除外設定」の初期設定配信、空き枠プレビュー生成、公開範囲・期限・除外設定の保存
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_*.gs,
 *       15_Repo_SlotExclusions.gs, 21_Domain_SlotPatternBuilder.gs, 30_Svc_Slots.gs, 31a_Svc_SlotPublish_Overview.gs
 */
const SvcSlotPublish = (() => {
  function getSlotPublishInitConfig(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    SvcSlotPublishOverview.ensureMirrorReadyQuiet(ss);
    const ctx = SvcSlots.getCurrentContext(ss);
    const cfg = ctx.cfg;
    const K = Config.SETTING_KEYS;

    const rawYear = String(cfg[K.TARGET_YEAR] === undefined || cfg[K.TARGET_YEAR] === null ? '' : cfg[K.TARGET_YEAR]).trim();
    const rawTerm = UtilText.cleanText(cfg[K.TARGET_TERM]) || '自動';
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ss);
    const autoPeriod = UtilDate.resolveTargetPeriod(new Date(), '', '自動', true);
    const savedExclusions = RepoSlotExclusions.loadExclusionRules(ss).filter(r => r.enabled);

    return {
      ok: true,
      rawTargetYear: rawYear,
      rawTargetTerm: rawTerm,
      currentPeriod: ctx.period,
      autoPeriod,
      publishScope: ctx.publishScope,
      deadline: ctx.deadline,
      commonDeadline: ctx.commonDeadline,
      manualStop: ctx.manualStop,
      stopAccept: ctx.stopAccept,
      areaStates: ctx.areaStates,
      areaOverview: SvcSlotPublishOverview.buildAreaOverview(ss, ctx),
      resolvedSheets: SvcSlotPublishOverview.resolveSheetsLabelForUrl(urls.defaultUrl, ctx.period),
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

  function updateEntryDeadlineAndLock(payload, ssOpt) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
      RepoSheetInit.ensureDeadlineSettingRow(ss);
      const K = Config.SETTING_KEYS;
      const p = payload || {};

      const prevScope = RepoSlotExclusions.getPublishScope(ss);
      if (p.publishScope !== undefined) RepoSlotExclusions.setPublishScope(ss, p.publishScope);
      if (p.deadlineInput !== undefined) {
        writeTextSettingCell(ss, K.ENTRY_DEADLINE, parseOrFormatDeadlineField(p.deadlineInput, '共通回答期限'), '共通の回答期限');
      }
      if (p.kantoDeadlineInput !== undefined) {
        writeTextSettingCell(ss, K.ENTRY_DEADLINE_KANTO, parseOrFormatDeadlineField(p.kantoDeadlineInput, '関東エリア回答期限'), '関東専用の回答期限');
      }
      if (p.kansaiDeadlineInput !== undefined) {
        writeTextSettingCell(ss, K.ENTRY_DEADLINE_KANSAI, parseOrFormatDeadlineField(p.kansaiDeadlineInput, '関西エリア回答期限'), '関西専用の回答期限');
      }
      if (p.manualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT, Boolean(p.manualStop), '全国の新規応募送信を停止');
      }
      if (p.kantoManualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT_KANTO, Boolean(p.kantoManualStop), '関東のみ新規応募送信を停止');
      }
      if (p.kansaiManualStop !== undefined) {
        RepoSlotExclusions.setSettingValue(ss, K.STOP_ACCEPT_KANSAI, Boolean(p.kansaiManualStop), '関西のみ新規応募送信を停止');
      }

      if (prevScope !== RepoSlotExclusions.getPublishScope(ss)) {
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
        areaStates: ctx.areaStates,
        areaOverview: SvcSlotPublishOverview.buildAreaOverview(ss, ctx)
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function getSlotPublishPreview(scopeAreaRaw, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    SvcSlotPublishOverview.ensureMirrorReadyQuiet(ss);
    const ctx = SvcSlots.getCurrentContext(ss);
    const period = ctx.period;
    const scopeArea = RepoSlotExclusions.normalizeScope(scopeAreaRaw || 'すべて');
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ss);

    const baseInfo = RepoMaster.loadBases(ss);
    const { map: holidayMap, warning: holWarn } = RepoCalendar.getHolidayMap(period, ss);
    const closedRes = RepoCalendar.loadClosedDaysMap(period, baseInfo, ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(period, ss, scopeArea === 'すべて' ? {} : { scopeArea });
    const entries = RepoEntry.getAllEntries(ss);
    const savedRules = RepoSlotExclusions.loadExclusionRules(ss);

    const warnings = []
      .concat(holWarn ? [holWarn] : [])
      .concat(closedRes.warnings || [])
      .concat(docShift.warnings || []);

    const targetBases = baseInfo.bases.filter(b => scopeArea === 'すべて' ? true : b.area === scopeArea);
    const built = DomainSlotPatternBuilder.buildPatternsForBases({
      period, targetBases, baseInfo, doctorRecords: docShift.records,
      holidayMap, closedMap: closedRes.closedMap, entries, savedRules, scopeArea
    });

    return {
      ok: true,
      period,
      rawTargetYear: String(ctx.cfg[Config.SETTING_KEYS.TARGET_YEAR] || '').trim(),
      rawTargetTerm: UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.TARGET_TERM]) || '自動',
      publishScope: RepoSlotExclusions.getPublishScope(ss),
      previewScope: scopeArea,
      areaOverview: SvcSlotPublishOverview.buildAreaOverview(ss, ctx),
      resolvedSheets: SvcSlotPublishOverview.resolveSheetsLabelForUrl(urls.defaultUrl, period),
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
    SvcSlotPublishOverview.ensureMirrorReadyQuiet(ss);
    const K = Config.SETTING_KEYS;
    const scope = RepoSlotExclusions.normalizeScope(payload && payload.previewScope);

    if (payload && payload.targetYear !== undefined) {
      const yr = String(payload.targetYear || '').trim();
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_YEAR, yr ? Number(yr) : '');
    }
    if (payload && payload.targetTerm !== undefined) {
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_TERM, UtilText.cleanText(payload.targetTerm) || '自動');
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

      const ctx = SvcSlots.getCurrentContext(ss);
      return {
        ok: true,
        publishScope,
        previewScope,
        activeExclusionCount: savedRules.filter(r => r.enabled).length,
        totalCards: cacheRes.totalCards,
        builtAt: cacheRes.builtAt,
        boardRes,
        areaStates: ctx.areaStates,
        areaOverview: SvcSlotPublishOverview.buildAreaOverview(ss, ctx)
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