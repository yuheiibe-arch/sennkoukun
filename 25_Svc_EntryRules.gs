/**
- 役割: 応募枠の制約検証（自院勤務重複・18時以降の別拠点移動・12連勤防止・定期非常勤スポット上限）とマイページ表示データ整形
- 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs, SvcDoctorWorkdayGuard.gs
 */
const SvcEntryRules = (() => {
  const MAX_CONSECUTIVE_DAYS = 11; // 11連勤まで許容、12連勤以上はブロック

  function toDoctorVisibleStatus(entry) {
    if (entry.status === '取り下げ') return '取り下げ';
    if (entry.mailStatus === '送信済') {
      if (entry.status === '確定') return '確定';
      if (entry.status === '見送り') return 'お見送り';
    }
    return '審査中';
  }

  function isNightOrLateSlot(startHour, endHour) {
    const s = Number(startHour);
    const e = Number(endHour);
    return e > 18 || s >= 18 || (s === 17 && e === 20);
  }

  function endsAt18Daytime(startHour, endHour) {
    const s = Number(startHour);
    const e = Number(endHour);
    return e === 18 && s < 18;
  }

  function hasCrossBaseTransferConflict(baseA, sA, eA, baseB, sB, eB) {
    if (!baseA || !baseB || baseA === baseB) return false;
    const aEnds18 = endsAt18Daytime(sA, eA);
    const bEnds18 = endsAt18Daytime(sB, eB);
    const aIsNight = isNightOrLateSlot(sA, eA);
    const bIsNight = isNightOrLateSlot(sB, eB);
    return (aEnds18 && bIsNight) || (bEnds18 && aIsNight);
  }

  function calcMaxConsecutiveDays(ymdArray) {
    const sorted = Array.from(new Set((ymdArray || []).filter(Boolean))).sort();
    if (sorted.length === 0) return 0;
    let maxRun = 1;
    let curRun = 1;
    for (let i = 1; i < sorted.length; i++) {
      const prev = UtilDate.parseYmd(sorted[i - 1]);
      const cur = UtilDate.parseYmd(sorted[i]);
      if (!prev || !cur) continue;
      const diff = Math.round((cur.getTime() - prev.getTime()) / 86400000);
      if (diff === 1) {
        curRun++;
        if (curRun > maxRun) maxRun = curRun;
      } else if (diff > 1) {
        curRun = 1;
      }
    }
    return maxRun;
  }

  function resolveWorkdayProfileSafe(licenseNo, period, holidayMapOpt) {
    if (typeof SvcDoctorWorkdayGuard !== 'undefined' && typeof SvcDoctorWorkdayGuard.getDoctorWorkdayProfile === 'function') {
      return SvcDoctorWorkdayGuard.getDoctorWorkdayProfile(licenseNo, period, holidayMapOpt);
    }
    return {
      licenseNo: UtilText.cleanText(licenseNo),
      empType: '',
      isFullTime: false,
      isPartTime: false,
      isExistingWorker: false,
      showWage: true,
      ownSlotsByDate: {},
      contractHoursByMonth: {},
      spotLimitByMonth: {}
    };
  }

  /** 対象月のスポット上限時間を返す（常勤はnull、定期非常勤は 80 - 当月契約時間、スポットは80h） */
  function resolveMonthSpotLimit(ym, profile, defaultLimitOpt) {
    const isFullTime = Boolean(profile && profile.isFullTime);
    if (isFullTime) return null;
    const defaultLimit = Number(defaultLimitOpt || (Config && Config.RULES && Config.RULES.MONTHLY_LIMIT_HOURS) || 80);
    const isPartTime = Boolean(profile && profile.isPartTime);
    if (!isPartTime || !ym) return defaultLimit;

    if (profile.spotLimitByMonth && profile.spotLimitByMonth[ym] !== undefined && profile.spotLimitByMonth[ym] !== null) {
      return Math.max(0, Number(profile.spotLimitByMonth[ym]));
    }
    if (profile.contractHoursByMonth && profile.contractHoursByMonth[ym] !== undefined && profile.contractHoursByMonth[ym] !== null) {
      return Math.max(0, defaultLimit - Number(profile.contractHoursByMonth[ym] || 0));
    }
    return defaultLimit;
  }

  /** カート送信アイテム群を検証し、受付可能枠(acceptedItems)と除外理由(skippedItems)に振り分ける */
  function validateCartSubmission(cartItems, slotCards, myActiveEntries, profile, defaultLimitOpt) {
    const ownSlotsMap = (profile && profile.ownSlotsByDate) || {};
    const isFullTime = Boolean(profile && profile.isFullTime);
    const cardMap = {};
    (slotCards || []).forEach(c => { cardMap[c.cardId] = c; });

    const workingYmdSet = new Set();
    Object.keys(ownSlotsMap).forEach(ymd => {
      if (Array.isArray(ownSlotsMap[ymd]) && ownSlotsMap[ymd].length > 0) workingYmdSet.add(ymd);
    });
    (myActiveEntries || []).forEach(e => { if (e.ymd) workingYmdSet.add(e.ymd); });

    const monthCommittedHours = {};
    (myActiveEntries || []).forEach(e => {
      const ym = e.ym || String(e.ymd || '').slice(0, 7);
      if (!ym) return;
      monthCommittedHours[ym] = (monthCommittedHours[ym] || 0) + Number(e.hours || 0);
    });

    const acceptedItems = [];
    const skippedItems = [];
    const acceptedForOverlapCheck = [...(myActiveEntries || [])];

    (cartItems || []).forEach(item => {
      const cardId = `${UtilText.cleanText(item.baseKey)}__${UtilDate.toYmd(item.ymd)}`;
      const card = cardMap[cardId];
      const reqOptId = UtilText.cleanText(item.optionId);
      const labelFallback = `${UtilText.cleanText(item.ymd)} ${UtilText.cleanText(item.baseName || item.baseKey)} (${item.startHour}-${item.endHour})`;

      if (!card) {
        skippedItems.push(`${labelFallback}：他の医師で確定済みとなったため除外されました`);
        return;
      }
      const matchedOpt = (card.options || []).find(
        o => o.available !== false && (o.id === reqOptId || (o.startHour === Number(item.startHour) && o.endHour === Number(item.endHour)))
      );
      if (!matchedOpt) {
        skippedItems.push(`${labelFallback}：一部時間帯が確定済みとなったため除外されました`);
        return;
      }

      const ownDaySlots = ownSlotsMap[card.ymd] || [];
      const ownConflict = ownDaySlots.find(ow =>
        UtilDate.hasHourOverlap(ow.startHour, ow.endHour, matchedOpt.startHour, matchedOpt.endHour) ||
        hasCrossBaseTransferConflict(card.baseKey, matchedOpt.startHour, matchedOpt.endHour, ow.baseKey, ow.startHour, ow.endHour)
      );
      if (ownConflict) {
        skippedItems.push(`${labelFallback}：ご自身の勤務（${ownConflict.displayName || '自院'} ${ownConflict.startHour}-${ownConflict.endHour}）と重複または移動不可のため除外されました`);
        return;
      }

      const selfConflict = acceptedForOverlapCheck.find(a =>
        a.ymd === card.ymd && (
          UtilDate.hasHourOverlap(a.startHour, a.endHour, matchedOpt.startHour, matchedOpt.endHour) ||
          hasCrossBaseTransferConflict(card.baseKey, matchedOpt.startHour, matchedOpt.endHour, a.baseKey, a.startHour, a.endHour)
        )
      );
      if (selfConflict) {
        skippedItems.push(`${labelFallback}：ご自身の同日他枠（${selfConflict.base || selfConflict.baseKey} ${selfConflict.startHour}-${selfConflict.endHour}）と重複または移動不可のため除外されました`);
        return;
      }

      const simDays = Array.from(workingYmdSet).concat([card.ymd]);
      if (calcMaxConsecutiveDays(simDays) > MAX_CONSECUTIVE_DAYS) {
        skippedItems.push(`${labelFallback}：12連勤以上となるため除外されました`);
        return;
      }

      const ym = card.ym || String(card.ymd || '').slice(0, 7);
      const monthLimit = resolveMonthSpotLimit(ym, profile, defaultLimitOpt);
      const optHours = Number(matchedOpt.hours || 0);
      if (!isFullTime && monthLimit !== null && ym) {
        const nextMonthTotal = (monthCommittedHours[ym] || 0) + optHours;
        if (nextMonthTotal > monthLimit) {
          skippedItems.push(`${labelFallback}：${Number(ym.split('-')[1])}月のスポット上限（${monthLimit}時間）を超えるため除外されました`);
          return;
        }
        monthCommittedHours[ym] = nextMonthTotal;
      }

      acceptedItems.push({ card, opt: matchedOpt });
      workingYmdSet.add(card.ymd);
      acceptedForOverlapCheck.push({
        base: card.canonical,
        baseKey: card.baseKey,
        ymd: card.ymd,
        startHour: matchedOpt.startHour,
        endHour: matchedOpt.endHour
      });
    });

    return { acceptedItems, skippedItems };
  }

  /** 医師本人のマイページ表示データを構築する（常勤時は80時間上限と賃金情報を除外、定期非常勤は 80 - 契約時間 を上限とする） */
  function buildMyPageData(doctor, ssOpt, workdayProfileOpt) {
    const ctx = SvcSlots.getCurrentContext(ssOpt);
    const profile = workdayProfileOpt || resolveWorkdayProfileSafe(doctor.licenseNo, ctx.period);
    const isFullTime = Boolean(profile && profile.isFullTime);
    const isPartTime = Boolean(!isFullTime && profile && profile.isPartTime);
    const showWage = profile ? Boolean(profile.showWage) : !isFullTime;
    const defaultLimit = Number(ctx.monthlyLimit || 80);

    const allEntries = RepoEntry.getAllEntries(ctx.ss);
    const myEntries = allEntries
      .filter(e => e.licenseNo === doctor.licenseNo && e.ymd >= ctx.period.startYmd && e.ymd <= ctx.period.endYmd)
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));

    const monthStatsMap = {};
    ctx.period.months.forEach(ym => {
      const [yStr, mStr] = ym.split('-');
      const monthLimit = resolveMonthSpotLimit(ym, profile, defaultLimit);
      const contractHours = isPartTime && profile && profile.contractHoursByMonth
        ? Number(profile.contractHoursByMonth[ym] || 0)
        : 0;

      monthStatsMap[ym] = {
        ym,
        monthNum: Number(mStr),
        monthLabel: `${Number(yStr)}年${Number(mStr)}月`,
        confirmedHours: 0,
        pendingHours: 0,
        contractHours,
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
      if (st) {
        if (visStatus === '確定') st.confirmedHours += Number(e.hours || 0);
        else if (visStatus === '審査中') st.pendingHours += Number(e.hours || 0);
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
        dailyWage: showWage ? e.dailyWage : null,
        dailyLabel: (showWage && e.dailyWage !== null && e.dailyWage !== undefined && e.dailyWage !== '')
          ? `${e.isProvisional ? '仮日給' : '日給'}：${Number(e.dailyWage).toLocaleString('ja-JP')}円`
          : '',
        wageDetail: showWage ? e.wageDetail : '',
        isProvisional: showWage ? Boolean(e.isProvisional) : false,
        status: visStatus,
        visibleStatus: visStatus,
        canWithdraw: (visStatus === '審査中' && e.status === '未処理')
      };
    });

    Object.values(monthStatsMap).forEach(st => {
      if (isFullTime) {
        st.remainHours = null;
        st.remainingHours = null;
        st.limit = null;
        st.overLimit = false;
      } else {
        const mLimit = resolveMonthSpotLimit(st.ym, profile, defaultLimit);
        const rem = Math.max(0, mLimit - st.confirmedHours);
        st.remainHours = rem;
        st.remainingHours = rem;
        st.limit = mLimit;
        st.overLimit = st.confirmedHours > mLimit;
      }
    });

    return {
      period: ctx.period,
      monthlyLimit: isFullTime ? null : defaultLimit,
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
    resolveWorkdayProfileSafe,
    resolveMonthSpotLimit,
    validateCartSubmission,
    buildMyPageData
  });
})();