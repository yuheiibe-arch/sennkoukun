/**
 * 役割: マイページ表示用の応募一覧・月別稼働集計・既存分目安給与（定期契約＋申請済）・例外月警告データの整形
 * 依存するファイル: 00_Config.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs, 25_Svc_EntryRules_Overtime.gs
 */
const SvcEntryRulesMyPage = (() => {
  function toDoctorVisibleStatus(entry) {
    if (entry.status === '取り下げ') return '取り下げ';
    if (entry.mailStatus === '送信済') {
      if (entry.status === '確定') return '確定';
      if (entry.status === '見送り') return 'お見送り';
    }
    return '審査中';
  }

  function buildMyPageData(doctor, ssOpt, workdayProfileOpt) {
    const ot = SvcEntryRulesOvertime;
    const ctx = SvcSlots.getCurrentContext(ssOpt);
    const profile = workdayProfileOpt || ot.resolveWorkdayProfileSafe(doctor.licenseNo, ctx.period);
    const isFullTime = Boolean(profile && profile.isFullTime);
    const isPartTime = Boolean(!isFullTime && profile && profile.isPartTime);
    const showWage = profile ? Boolean(profile.showWage) : !isFullTime;
    const defaultLimit = Number(ctx.monthlyLimit || ot.BASE_LIMIT_HOURS);

    const allEntries = RepoEntry.getAllEntries(ctx.ss);
    const myEntries = allEntries
      .filter(e => e.licenseNo === doctor.licenseNo && e.ymd >= ctx.period.startYmd && e.ymd <= ctx.period.endYmd)
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));

    const monthStatsMap = {};
    ctx.period.months.forEach(ym => {
      const [yStr, mStr] = ym.split('-');
      const monthLimit = ot.resolveMonthSpotLimit(ym, profile, defaultLimit);
      const contractHours = isPartTime && profile && profile.contractHoursByMonth
        ? Number(profile.contractHoursByMonth[ym] || 0)
        : 0;
      const contractWage = (showWage && isPartTime && profile && profile.contractWageByMonth)
        ? Number(profile.contractWageByMonth[ym] || 0)
        : 0;
      const hasContractWage = Boolean(
        showWage && isPartTime && (
          (profile && profile.contractWageHasAnyByMonth && profile.contractWageHasAnyByMonth[ym]) ||
          contractWage > 0
        )
      );

      monthStatsMap[ym] = {
        ym,
        monthNum: Number(mStr),
        monthLabel: `${Number(yStr)}年${Number(mStr)}月`,
        confirmedHours: 0,
        pendingHours: 0,
        contractHours,
        contractWage: showWage ? contractWage : null,
        hasContractWage,
        confirmedWage: 0,
        pendingWage: 0,
        submittedWage: showWage ? 0 : null,
        existingWage: showWage ? contractWage : null,
        hasSubmittedWage: false,
        hasExistingWage: hasContractWage,
        remainHours: monthLimit,
        remainingHours: monthLimit,
        limit: monthLimit,
        overLimit: false
      };
    });

    const activeCommitments = [];
    const formattedEntries = myEntries.map(e => {
      const visStatus = toDoctorVisibleStatus(e);
      const st = monthStatsMap[e.ym];
      const hasEntryWage = showWage && e.dailyWage !== null && e.dailyWage !== undefined && e.dailyWage !== '' && !isNaN(Number(e.dailyWage));

      if (st) {
        if (visStatus === '確定') {
          st.confirmedHours += Number(e.hours || 0);
          if (hasEntryWage) {
            st.confirmedWage += Number(e.dailyWage);
            st.hasSubmittedWage = true;
          }
        } else if (visStatus === '審査中') {
          st.pendingHours += Number(e.hours || 0);
          if (hasEntryWage) {
            st.pendingWage += Number(e.dailyWage);
            st.hasSubmittedWage = true;
          }
        }
      }

      const displayName = Config.RULES.DUAL_DEPT_BASES.includes(e.base) ? `${e.base}（${e.dept}）` : e.base;

      if (visStatus === '確定' || visStatus === '審査中') {
        activeCommitments.push({
          entryId: e.entryId,
          baseKey: e.baseKey,
          displayName,
          ymd: e.ymd,
          ym: e.ym,
          startHour: e.startHour,
          endHour: e.endHour,
          hours: e.hours,
          dailyWage: hasEntryWage ? Number(e.dailyWage) : null,
          status: visStatus,
          visibleStatus: visStatus
        });
      }

      return {
        entryId: e.entryId,
        receiptId: e.receiptId,
        submittedAt: e.submittedAt,
        base: e.base,
        displayName,
        dept: e.dept,
        ymd: e.ymd,
        ym: e.ym,
        dowJa: e.dowJa,
        startHour: e.startHour,
        endHour: e.endHour,
        hours: e.hours,
        dailyWage: hasEntryWage ? Number(e.dailyWage) : null,
        dailyLabel: hasEntryWage
          ? `${e.isProvisional ? '仮日給' : '日給'}：${Number(e.dailyWage).toLocaleString('ja-JP')}円`
          : '',
        wageDetail: showWage ? e.wageDetail : '',
        isProvisional: showWage ? Boolean(e.isProvisional) : false,
        status: visStatus,
        visibleStatus: visStatus,
        canWithdraw: (visStatus === '審査中' && e.status === '未処理')
      };
    });

    const monthTotalsForRules = {};
    Object.values(monthStatsMap).forEach(st => {
      const totalUsed = st.confirmedHours + st.pendingHours;
      monthTotalsForRules[st.ym] = totalUsed;
      if (isFullTime || !showWage) {
        st.contractWage = null;
        st.submittedWage = null;
        st.existingWage = null;
        st.hasExistingWage = false;
      } else {
        st.submittedWage = st.confirmedWage + st.pendingWage;
        st.existingWage = Number(st.contractWage || 0) + st.submittedWage;
        st.hasExistingWage = Boolean(st.hasContractWage || st.hasSubmittedWage);
      }

      if (isFullTime) {
        st.remainHours = null;
        st.remainingHours = null;
        st.limit = null;
        st.overLimit = false;
      } else {
        const mLimit = ot.resolveMonthSpotLimit(st.ym, profile, defaultLimit);
        const rem = Math.max(0, mLimit - st.confirmedHours);
        st.remainHours = rem;
        st.remainingHours = rem;
        st.limit = mLimit;
        st.overLimit = totalUsed > ot.EXCEPTION_LIMIT_HOURS;
      }
    });

    const exceptionRules = isFullTime
      ? { exceptionMonths: [], requiresConsent: false, errors: [] }
      : ot.evaluateExceptionMonthRules(ctx.period.months, monthTotalsForRules, true);

    return {
      period: ctx.period,
      monthlyLimit: isFullTime ? null : defaultLimit,
      exceptionLimit: isFullTime ? null : ot.EXCEPTION_LIMIT_HOURS,
      maxExceptionMonths: isFullTime ? null : ot.MAX_EXCEPTION_MONTHS,
      exceptionMonths: exceptionRules.exceptionMonths,
      exceptionWarnings: exceptionRules.errors,
      isFullTime,
      isPartTime,
      showWage,
      doctorWorkdayProfile: profile,
      stopAccept: ctx.stopAccept,
      months: ctx.period.months.map(ym => monthStatsMap[ym]),
      entries: formattedEntries,
      activeCommitments
    };
  }

  return Object.freeze({
    toDoctorVisibleStatus,
    buildMyPageData
  });
})();