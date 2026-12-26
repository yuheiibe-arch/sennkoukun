/**
 * 役割: 管理者ワークベンチの統括（担当者連動、招待医師の所属・雇用形態同期、複数担当者の二重確定防止ガード、確定時の空き枠キャッシュ即時破棄）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_*.gs, 12_Repo_DoctorEmpType.gs, 20_Domain_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin_Board.gs, 32_Svc_InviteMail.gs, 41_AdminWeb.gs
 */
const SvcAdmin = (() => {
  const PROP_ADMIN_DRAFT = 'ADMIN_WORKBENCH_DRAFT_V1';
  const SLOTS_CACHE_META_KEY = 'SLOTS_CACHE_META_V1';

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

    return names.length === 0 ? ['事務局担当'] : names;
  }

  function getWorkbenchPayload(selectedYmdOpt) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (typeof RepoSheetInit !== 'undefined' && typeof RepoSheetInit.ensureDeadlineSettingRow === 'function') {
      RepoSheetInit.ensureDeadlineSettingRow(ss);
    }
    const ctx = SvcSlots.getCurrentContext(ss);

    try {
      RepoDoctorEmpType.syncInvitedEmpTypes(ctx.ss, ctx.period, false);
    } catch (e) {}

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
    for (let attempt = 0; attempt < 4; attempt++) {
      if (lock.tryLock(7000)) {
        acquired = true;
        break;
      }
      Utilities.sleep(200 + Math.floor(Math.random() * 250));
    }
    if (!acquired) lock.waitLock(12000);

    try {
      const ctx = SvcSlots.getCurrentContext();
      const updateById = {};
      let fallbackStaff = '';
      updates.forEach(u => {
        if (!u || !u.entryId) return;
        const validStatus = ['未処理', '確定', '見送り'].includes(u.status) ? u.status : '';
        const staffName = UtilText.cleanText(u.staffName || '');
        if (staffName && !fallbackStaff) fallbackStaff = staffName;
        if (validStatus || staffName) updateById[u.entryId] = { status: validStatus, staffName };
      });

      const currentEntries = RepoEntry.getAllEntries(ctx.ss);

      const confirmedPool = currentEntries.filter(e => {
        if (!e || e.status !== '確定') return false;
        const planned = updateById[e.entryId];
        return !(planned && planned.status && planned.status !== '確定');
      });

      const newlyConfirmed = [];
      const protectedConflicts = [];
      let changedCount = 0;
      let confirmedChanged = false;

      currentEntries.forEach(e => {
        const upd = updateById[e.entryId];
        if (!upd || e.status === '取り下げ') return;

        if (upd.status === '確定') {
          const myDocKey = String(e.licenseNo || e.name || '').trim();
          const hitExisting = confirmedPool.find(other => {
            if (other.entryId === e.entryId) return false;
            const otherDocKey = String(other.licenseNo || other.name || '').trim();
            if (otherDocKey === myDocKey) return false;
            if (other.ymd !== e.ymd || other.baseKey !== e.baseKey) return false;
            return UtilDate.hasHourOverlap(other.startHour, other.endHour, e.startHour, e.endHour);
          });

          if (hitExisting) {
            protectedConflicts.push({
              entryId: e.entryId,
              ymd: e.ymd,
              base: e.base,
              loserName: e.name,
              winnerName: hitExisting.name
            });
            if (e.status !== '見送り') {
              if (e.status === '確定') confirmedChanged = true;
              e.status = '見送り';
              if (e.mailStatus !== '送信済') e.mailStatus = '未送信';
              changedCount++;
            }
            return;
          }
        }

        let rowChanged = false;
        if (upd.status && e.status !== upd.status) {
          if (e.status === '確定' || upd.status === '確定') {
            confirmedChanged = true;
          }
          e.status = upd.status;
          if ((e.status === '確定' || e.status === '見送り') && e.mailStatus !== '送信済') {
            e.mailStatus = '未送信';
          }
          rowChanged = true;
        }
        if (upd.status === '確定') {
          newlyConfirmed.push(e);
          if (!confirmedPool.some(x => x.entryId === e.entryId)) {
            confirmedPool.push(e);
          }
        }
        if (upd.staffName && e.staffName !== upd.staffName) {
          e.staffName = upd.staffName;
          rowChanged = true;
        }
        if (rowChanged) changedCount++;
      });

      let autoRejectedCount = 0;
      if (newlyConfirmed.length > 0) {
        currentEntries.forEach(other => {
          if (!other || other.status !== '未処理') return;
          if (updateById[other.entryId] && updateById[other.entryId].status === '確定') return;

          const otherDocKey = String(other.licenseNo || other.name || '').trim();
          const hitWinner = newlyConfirmed.find(win => {
            const winDocKey = String(win.licenseNo || win.name || '').trim();
            if (!winDocKey || winDocKey === otherDocKey) return false;
            if (win.ymd !== other.ymd || win.baseKey !== other.baseKey) return false;
            return UtilDate.hasHourOverlap(win.startHour, win.endHour, other.startHour, other.endHour);
          });

          if (hitWinner) {
            other.status = '見送り';
            other.mailStatus = '未送信';
            if (fallbackStaff && !other.staffName) other.staffName = fallbackStaff;
            autoRejectedCount++;
            changedCount++;
          }
        });
      }

      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      const evaluated = DomainOverlap.evaluateEntries(currentEntries, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      // 「確定」枠の増減（または被り表示ON時のステータス変更）があれば医師向け空き枠キャッシュを即座に破棄し、他医師画面から確定枠を即時非表示にする
      if (confirmedChanged || (ctx.showOverlap && changedCount > 0)) {
        try {
          CacheService.getScriptCache().remove(SLOTS_CACHE_META_KEY);
        } catch (e) {}
      }

      if (typeof RepoRecruitmentBoard !== 'undefined') RepoRecruitmentBoard.syncBoardFromEntries(ctx.ss);
      if (transferMatrixAfter) SvcTransfer.transferToConfirmationMatrix();

      return {
        ok: true,
        changedCount,
        autoRejectedCount,
        protectedConflicts,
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
      if (typeof RepoRecruitmentBoard === 'undefined') throw new Error('募集枠一覧モジュールが見つかりません。');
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