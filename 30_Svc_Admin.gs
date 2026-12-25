/**
 * 役割: 管理者ワークベンチの統括（担当者連動、招待医師一覧・応募URL配信、エリア別回答期限配信、一時保存、採否一括反映、アーカイブ実行）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_*.gs, 20_Domain_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin_Board.gs, 32_Svc_InviteMail.gs, 41_AdminWeb.gs
 */
const SvcAdmin = (() => {
  const PROP_ADMIN_DRAFT = 'ADMIN_WORKBENCH_DRAFT_V1';

  function loadStaffList(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = (typeof Config !== 'undefined' && Config.SHEETS && Config.SHEETS.STAFF) || '担当者';
    const sh = ss.getSheetByName(sheetName);
    const names = [];

    if (sh && sh.getLastRow() >= 2) {
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(1, sh.getLastColumn())).getDisplayValues();
      vals.forEach(row => {
        const nameCol = UtilText.cleanText(row[0]);
        const activeRaw = row[1];
        const isActive = !(activeRaw === false || String(activeRaw).toUpperCase() === 'FALSE');
        const candidate = nameCol || UtilText.cleanText(row[1]);
        if (candidate && candidate !== 'TRUE' && candidate !== 'FALSE' && isActive && names.indexOf(candidate) === -1) {
          names.push(candidate);
        }
      });
    }

    if (names.length === 0) {
      return ['事務局担当'];
    }
    return names;
  }

  function getWorkbenchPayload(selectedYmdOpt) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (typeof RepoSheetInit !== 'undefined' && typeof RepoSheetInit.ensureDeadlineSettingRow === 'function') {
      RepoSheetInit.ensureDeadlineSettingRow(ss);
    }
    const ctx = SvcSlots.getCurrentContext(ss);
    const invited = (typeof SvcInviteMail !== 'undefined' && typeof SvcInviteMail.getEnrichedInvitedDoctors === 'function')
      ? SvcInviteMail.getEnrichedInvitedDoctors(ctx.ss)
      : RepoEntry.getInvitedDoctors(ctx.ss);

    const evaluated = DomainOverlap.evaluateEntries(
      DomainOverlap.sortEntriesForReview(RepoEntry.getAllEntries(ctx.ss)),
      invited,
      ctx.period,
      ctx.monthlyLimit
    );
    const baseInfo = RepoMaster.loadBases(ctx.ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(ctx.period, ctx.ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(ctx.period, ctx.ss);
    const staffList = loadStaffList(ctx.ss);

    const defaultYmd = UtilDate.toYmd(selectedYmdOpt) ||
      (evaluated.entries[0] ? evaluated.entries[0].ymd : ctx.period.startYmd);

    const timetable = SvcAdminBoard.buildDayTimetable(
      defaultYmd, ctx.period, baseInfo, docShift.records, holidayMap, evaluated.entries
    );
    const statistics = SvcAdminBoard.computeDoctorStatistics(evaluated.entries, invited, ctx.period);
    const mailTargets = SvcMail.getPendingMailTargets('');
    if (mailTargets && (!mailTargets.staffList || mailTargets.staffList.length === 0)) {
      mailTargets.staffList = staffList;
      mailTargets.selectedStaff = staffList[0] || '';
    }

    const applicantUrl = (typeof AdminWeb !== 'undefined' && typeof AdminWeb.getApplicantUrl === 'function')
      ? AdminWeb.getApplicantUrl()
      : '';

    const rawDraft = PropertiesService.getScriptProperties().getProperty(PROP_ADMIN_DRAFT);
    let savedDraft = null;
    if (rawDraft) {
      try { savedDraft = JSON.parse(rawDraft); } catch (e) { savedDraft = null; }
    }

    return {
      period: ctx.period,
      publishScope: ctx.publishScope,
      deadline: ctx.deadline,
      commonDeadline: ctx.commonDeadline,
      manualStop: ctx.manualStop,
      stopAccept: ctx.stopAccept,
      areaStates: ctx.areaStates,
      monthlyLimit: ctx.monthlyLimit,
      applicantUrl,
      invitedDoctors: invited,
      selectedYmd: defaultYmd,
      staffList,
      overLimitAlerts: evaluated.overLimitAlerts,
      entries: evaluated.entries,
      timetable,
      statistics,
      mailTargets,
      savedDraft
    };
  }

  function saveWorkbenchDraft(draftObj) {
    const payload = {
      savedAt: UtilDate.nowTimestamp(),
      mailEdits: (draftObj && draftObj.mailEdits) || {},
      selectedLicenses: (draftObj && draftObj.selectedLicenses) || [],
      selectedStaff: UtilText.cleanText(draftObj && draftObj.selectedStaff),
      noteMemo: UtilText.cleanText(draftObj && draftObj.noteMemo)
    };
    PropertiesService.getScriptProperties().setProperty(PROP_ADMIN_DRAFT, JSON.stringify(payload));
    return { ok: true, savedAt: payload.savedAt };
  }

  function batchUpdateEntryStatuses(updates, transferMatrixAfter) {
    if (!Array.isArray(updates) || updates.length === 0) {
      throw new Error('更新対象の応募データが選択されていません。');
    }
    const lock = LockService.getScriptLock();
    let acquired = false;
    for (let attempt = 0; attempt < 3; attempt++) {
      if (lock.tryLock(8000)) {
        acquired = true;
        break;
      }
      Utilities.sleep(250 * (attempt + 1));
    }
    if (!acquired) {
      lock.waitLock(12000);
    }

    try {
      const ctx = SvcSlots.getCurrentContext();
      const updateById = {};
      updates.forEach(u => {
        if (!u || !u.entryId) return;
        const validStatus = ['未処理', '確定', '見送り'].includes(u.status) ? u.status : '';
        const staffName = UtilText.cleanText(u.staffName || '');
        if (validStatus || staffName) {
          updateById[u.entryId] = { status: validStatus, staffName };
        }
      });

      const currentEntries = RepoEntry.getAllEntries(ctx.ss);
      let changedCount = 0;
      currentEntries.forEach(e => {
        const upd = updateById[e.entryId];
        if (!upd || e.status === '取り下げ') return;

        let rowChanged = false;
        if (upd.status && e.status !== upd.status) {
          e.status = upd.status;
          if (e.status === '確定') {
            e.mailStatus = '未送信';
          }
          rowChanged = true;
        }
        if (upd.staffName && e.staffName !== upd.staffName) {
          e.staffName = upd.staffName;
          rowChanged = true;
        }
        if (rowChanged) changedCount++;
      });

      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      const evaluated = DomainOverlap.evaluateEntries(currentEntries, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      if (typeof RepoRecruitmentBoard !== 'undefined') {
        RepoRecruitmentBoard.syncBoardFromEntries(ctx.ss);
      }
      if (transferMatrixAfter) {
        SvcTransfer.transferToConfirmationMatrix();
      }

      return {
        ok: true,
        changedCount,
        overLimitAlerts: evaluated.overLimitAlerts
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function archivePeriodBoard() {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (typeof RepoRecruitmentBoard === 'undefined') {
        throw new Error('募集枠一覧モジュールが見つかりません。');
      }
      return RepoRecruitmentBoard.archiveCurrentBoard();
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    loadStaffList,
    getWorkbenchPayload,
    saveWorkbenchDraft,
    batchUpdateEntryStatuses,
    archivePeriodBoard
  });
})();