/**
 * 役割: 管理者画面向けの2診考慮タイムテーブル構築、採用確定・見送り反映、一時保存、統計・月間平均、アーカイブ実行
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_*.gs, 20_Domain_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs
 */
const SvcAdmin = (() => {
  const PROP_ADMIN_DRAFT = 'ADMIN_WORKBENCH_DRAFT_V1';

  /** 指定日・対象期の常勤／定期非常勤シフトから1診目・2診目の時間配置を算出する */
  function buildDayTimetable(ymd, period, baseInfo, doctorRecords, holidayMap, entries) {
    const dm = UtilDate.getDayMeta(ymd);
    if (!dm) return [];
    const isHol = Boolean(holidayMap && holidayMap[ymd]);
    const dayEntries = (entries || []).filter(e => e.ymd === ymd && e.status !== '取り下げ');

    // 拠点ごとに既存シフト（1診・2診）と応募枠をまとめる
    const occByBase = {};
    baseInfo.bases.forEach(b => {
      occByBase[b.baseKey] = { slot1: [], slot2: [] };
    });

    doctorRecords.forEach(rec => {
      const { blocks } = NoteParser.parseDoctorRecord(rec, baseInfo.resolveBaseKey);
      blocks.forEach(blk => {
        if (ymd < blk.startYmd || ymd > blk.endYmd) return;
        if (blk.joinDate && ymd < blk.joinDate) return;
        if (blk.leaveDate && ymd > blk.leaveDate) return;
        if (dm.isYearEnd && !blk.yearEndWork) return;
        if (isHol && !blk.holidayWork) return;

        blk.shifts.forEach(sh => {
          if (!sh.dows.includes(dm.dow) || !sh.weeks.includes(dm.nthWeek)) return;
          const target = occByBase[sh.baseKey];
          if (!target) return;
          const seg = {
            doctorName: rec.name,
            empType: rec.empType,
            startHour: sh.startHour,
            endHour: sh.endHour
          };
          // 同一時間帯に既に配置がある場合は2診目レーンへ振り分け
          const overlaps1 = target.slot1.some(x => UtilDate.hasHourOverlap(x.startHour, x.endHour, sh.startHour, sh.endHour));
          if (!overlaps1) target.slot1.push(seg);
          else target.slot2.push(seg);
        });
      });
    });

    return baseInfo.bases
      .filter(b => (!b.openDate || ymd >= b.openDate))
      .map(b => {
        const occ = occByBase[b.baseKey] || { slot1: [], slot2: [] };
        const apps = dayEntries
          .filter(e => e.baseKey === b.baseKey)
          .map(e => ({
            entryId: e.entryId,
            submittedAt: e.submittedAt,
            confirmedAt: e.status === '確定' ? (e.mailAt || e.submittedAt) : '',
            licenseNo: e.licenseNo,
            doctorName: e.name,
            email: e.email,
            startHour: e.startHour,
            endHour: e.endHour,
            hours: e.hours,
            dailyWage: e.dailyWage,
            status: e.status,
            hasOverlap: e.hasOverlap,
            mailStatus: e.mailStatus
          }));

        return {
          baseKey: b.baseKey,
          canonical: b.canonical,
          displayName: b.displayName,
          dept: b.dept,
          area: b.area,
          pref: b.pref,
          closeHour: b.closeHour,
          slot1: occ.slot1,
          slot2: occ.slot2,
          applications: apps
        };
      });
  }

  /** 医師ごとの先行応募時間合計・確定時間合計・月間平均・採用率を算出する */
  function computeDoctorStatistics(entries, invitedDoctors, period) {
    const monthCount = Math.max(1, (period && period.months && period.months.length) || 6);
    const statsMap = {};

    (invitedDoctors || []).forEach(d => {
      statsMap[d.licenseNo] = {
        licenseNo: d.licenseNo,
        name: d.name,
        area: d.area,
        dept: d.dept,
        appliedHours: 0,
        confirmedHours: 0,
        rejectedHours: 0,
        withdrawnHours: 0,
        appliedCount: 0,
        confirmedCount: 0
      };
    });

    (entries || []).forEach(e => {
      if (period && (e.ymd < period.startYmd || e.ymd > period.endYmd)) return;
      if (!statsMap[e.licenseNo]) {
        statsMap[e.licenseNo] = {
          licenseNo: e.licenseNo,
          name: e.name,
          area: e.area,
          dept: e.dept,
          appliedHours: 0,
          confirmedHours: 0,
          rejectedHours: 0,
          withdrawnHours: 0,
          appliedCount: 0,
          confirmedCount: 0
        };
      }
      const st = statsMap[e.licenseNo];
      const h = Number(e.hours || 0);
      if (e.status === '取り下げ') {
        st.withdrawnHours += h;
        return;
      }
      st.appliedHours += h;
      st.appliedCount++;
      if (e.status === '確定') {
        st.confirmedHours += h;
        st.confirmedCount++;
      } else if (e.status === '見送り') {
        st.rejectedHours += h;
      }
    });

    const rows = Object.values(statsMap).map(r => ({
      ...r,
      appliedMonthlyAvg: Number((r.appliedHours / monthCount).toFixed(1)),
      confirmedMonthlyAvg: Number((r.confirmedHours / monthCount).toFixed(1)),
      adoptionRatePct: r.appliedHours > 0 ? Math.round((r.confirmedHours / r.appliedHours) * 100) : 0
    }));

    rows.sort((a, b) => b.confirmedHours - a.confirmedHours || b.appliedHours - a.appliedHours);

    const totalAppliedHours = rows.reduce((s, r) => s + r.appliedHours, 0);
    const totalConfirmedHours = rows.reduce((s, r) => s + r.confirmedHours, 0);
    const activeDoctorCount = rows.filter(r => r.appliedHours > 0).length;

    return {
      monthCount,
      summary: {
        totalAppliedHours,
        totalConfirmedHours,
        activeDoctorCount,
        avgAppliedPerDoctor: activeDoctorCount > 0 ? Number((totalAppliedHours / activeDoctorCount).toFixed(1)) : 0,
        avgConfirmedPerDoctor: activeDoctorCount > 0 ? Number((totalConfirmedHours / activeDoctorCount).toFixed(1)) : 0,
        monthlyAvgConfirmedAll: Number((totalConfirmedHours / monthCount).toFixed(1))
      },
      doctors: rows
    };
  }

  /** 管理者画面の初期データを一括取得する */
  function getWorkbenchPayload(selectedYmdOpt) {
    const ctx = SvcSlots.getCurrentContext();
    const invited = RepoEntry.getInvitedDoctors(ctx.ss);
    const evaluated = DomainOverlap.evaluateEntries(
      DomainOverlap.sortEntriesForReview(RepoEntry.getAllEntries(ctx.ss)),
      invited,
      ctx.period,
      ctx.monthlyLimit
    );
    const baseInfo = RepoMaster.loadBases(ctx.ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(ctx.period, ctx.ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(ctx.period, ctx.ss);

    const defaultYmd = UtilDate.toYmd(selectedYmdOpt) ||
      (evaluated.entries[0] ? evaluated.entries[0].ymd : ctx.period.startYmd);

    const timetable = buildDayTimetable(defaultYmd, ctx.period, baseInfo, docShift.records, holidayMap, evaluated.entries);
    const statistics = computeDoctorStatistics(evaluated.entries, invited, ctx.period);
    const mailTargets = SvcMail.getPendingMailTargets('');

    const rawDraft = PropertiesService.getScriptProperties().getProperty(PROP_ADMIN_DRAFT);
    let savedDraft = null;
    if (rawDraft) {
      try { savedDraft = JSON.parse(rawDraft); } catch (e) { savedDraft = null; }
    }

    return {
      period: ctx.period,
      monthlyLimit: ctx.monthlyLimit,
      selectedYmd: defaultYmd,
      overLimitAlerts: evaluated.overLimitAlerts,
      entries: evaluated.entries,
      timetable,
      statistics,
      mailTargets,
      savedDraft
    };
  }

  /** 管理者画面での一時保存（レビュー中のメール文面や作業メモを保持） */
  function saveWorkbenchDraft(draftObj) {
    const payload = {
      savedAt: UtilDate.nowTimestamp(),
      mailEdits: (draftObj && draftObj.mailEdits) || {},
      selectedLicenses: (draftObj && draftObj.selectedLicenses) || [],
      noteMemo: UtilText.cleanText(draftObj && draftObj.noteMemo)
    };
    PropertiesService.getScriptProperties().setProperty(PROP_ADMIN_DRAFT, JSON.stringify(payload));
    return { ok: true, savedAt: payload.savedAt };
  }

  /**
   * 複数応募行のステータス（確定／見送り／未処理）を一括更新し、
   * 希望集約・月間集計・募集枠一覧（【確定：〇〇】薄い赤着色）へ同時反映する（同時編集排他制御）
   */
  function batchUpdateEntryStatuses(updates, transferMatrixAfter) {
    if (!Array.isArray(updates) || updates.length === 0) {
      throw new Error('更新対象の応募データが選択されていません。');
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const statusMap = {};
      updates.forEach(u => {
        if (u && u.entryId && ['未処理', '確定', '見送り'].includes(u.status)) {
          statusMap[u.entryId] = u.status;
        }
      });

      const currentEntries = RepoEntry.getAllEntries(ctx.ss);
      let changedCount = 0;
      currentEntries.forEach(e => {
        if (statusMap[e.entryId] && e.status !== statusMap[e.entryId] && e.status !== '取り下げ') {
          e.status = statusMap[e.entryId];
          if (e.status === '確定') {
            e.mailStatus = '未送信';
          }
          changedCount++;
        }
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
      SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });

      return {
        ok: true,
        changedCount,
        overLimitAlerts: evaluated.overLimitAlerts
      };
    } finally {
      lock.releaseLock();
    }
  }

  /** 現在の募集枠一覧を「2026年度下期先行応募」等の名称でアーカイブ保存する */
  function archivePeriodBoard() {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      if (typeof RepoRecruitmentBoard === 'undefined') {
        throw new Error('募集枠一覧モジュールが見つかりません。');
      }
      return RepoRecruitmentBoard.archiveCurrentBoard();
    } finally {
      lock.releaseLock();
    }
  }

  return Object.freeze({
    getWorkbenchPayload,
    saveWorkbenchDraft,
    batchUpdateEntryStatuses,
    archivePeriodBoard
  });
})();