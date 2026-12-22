/**
 * 役割: 管理画面「募集枠生成・公開除外設定」タブのプレビュー取得・参照元切替・除外保存＆公開反映サービス
 * 依存: 00_Config.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_*.gs,
 *       15_Repo_SlotExclusions.gs, 21_Domain_SlotPatternBuilder.gs, 30_Svc_Slots.gs
 */
const SvcSlotPublish = (() => {
  function getSlotPublishPreview(scopeAreaRaw, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const ctx = SvcSlots.getCurrentContext(ss);
    const period = ctx.period;
    const scopeArea = RepoSlotExclusions.normalizeScope(scopeAreaRaw || ctx.publishScope);
    const doctorInfoUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_DOCTOR_INFO]);

    const resolvedSheets = {};
    ['DOCTOR_FULLTIME', 'DOCTOR_PARTTIME'].forEach(kind => {
      const r = SheetResolver.resolvePeriodMaster(
        doctorInfoUrl, kind, period.fiscalYear, period.term, Config.EXTERNAL_SCHEMA.DOCTOR_INFO
      );
      resolvedSheets[kind] = r.ok ? r.sheetName : `⚠️未検出（${r.reason}）`;
    });

    const baseInfo = RepoMaster.loadBases(ss);
    const { map: holidayMap, warning: holWarn } = RepoCalendar.getHolidayMap(period, ss);
    const closedRes = RepoCalendar.loadClosedDaysMap(period, baseInfo, ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(period, ss);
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

    return {
      ok: true,
      period,
      publishScope: RepoSlotExclusions.getPublishScope(ss),
      previewScope: scopeArea,
      doctorInfoUrl,
      migration2027Url: Config.DEFAULT_URLS.MIGRATION_2027,
      defaultDoctorInfoUrl: Config.DEFAULT_URLS.DOCTOR_INFO,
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
    if (payload && payload.targetYear !== undefined) {
      const yr = String(payload.targetYear || '').trim();
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_YEAR, yr ? Number(yr) : '');
    }
    if (payload && payload.targetTerm !== undefined) {
      RepoSlotExclusions.setSettingValue(ss, K.TARGET_TERM, UtilText.cleanText(payload.targetTerm) || '自動');
    }
    if (payload && payload.doctorInfoUrl !== undefined) {
      const u = UtilText.cleanText(payload.doctorInfoUrl);
      if (u) RepoSlotExclusions.setSettingValue(ss, K.URL_DOCTOR_INFO, u);
    }
    if (payload && payload.forceOpen !== undefined) {
      RepoSlotExclusions.setSettingValue(ss, K.FORCE_OPEN, Boolean(payload.forceOpen));
    }
    return getSlotPublishPreview(payload && payload.previewScope, ss);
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
    getSlotPublishPreview,
    updatePeriodAndSourceSettings,
    saveExclusionsAndPublish
  });
})();