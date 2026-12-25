/**
 * 役割: 応募枠の制約検証（自院勤務重複・18時以降の別拠点移動・12連勤防止・契約時間込みカート送信検証）と分割モジュールへの公開窓口
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 25_Svc_EntryRules_Overtime.gs, 25_Svc_EntryRules_MyPage.gs
 */
const SvcEntryRules = (() => {
  const MAX_CONSECUTIVE_DAYS = 11;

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

  function validateCartSubmission(cartItems, slotCards, myActiveEntries, profile, defaultLimitOpt, optionsOpt) {
    const opts = optionsOpt || {};
    const overtimeConsented = Boolean(opts.overtimeConsented);
    const selectedExceptionMonths = Array.isArray(opts.selectedExceptionMonths) ? opts.selectedExceptionMonths : [];
    const periodMonths = Array.isArray(opts.periodMonths) ? opts.periodMonths : [];

    const ownSlotsMap = (profile && profile.ownSlotsByDate) || {};
    const isFullTime = Boolean(profile && profile.isFullTime);
    const isPartTime = Boolean(!isFullTime && profile && profile.isPartTime);
    const cardMap = {};
    (slotCards || []).forEach(c => { cardMap[c.cardId] = c; });

    const workingYmdSet = new Set();
    Object.keys(ownSlotsMap).forEach(ymd => {
      if (Array.isArray(ownSlotsMap[ymd]) && ownSlotsMap[ymd].length > 0) workingYmdSet.add(ymd);
    });
    (myActiveEntries || []).forEach(e => { if (e.ymd) workingYmdSet.add(e.ymd); });

    const monthTotalMap = {};
    const contractHoursByMonth = {};
    const existingSpotHoursByMonth = {};
    const cartHoursByMonth = {};

    if (isPartTime && profile && profile.contractHoursByMonth) {
      Object.keys(profile.contractHoursByMonth).forEach(ym => {
        const cHrs = Number(profile.contractHoursByMonth[ym] || 0);
        contractHoursByMonth[ym] = cHrs;
        monthTotalMap[ym] = cHrs;
      });
    }
    (myActiveEntries || []).forEach(e => {
      const ym = e.ym || String(e.ymd || '').slice(0, 7);
      if (!ym) return;
      const h = Number(e.hours || 0);
      existingSpotHoursByMonth[ym] = (existingSpotHoursByMonth[ym] || 0) + h;
      monthTotalMap[ym] = (monthTotalMap[ym] || 0) + h;
    });

    const candidateItems = [];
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
      const optHours = Number(matchedOpt.hours || 0);
      cartHoursByMonth[ym] = (cartHoursByMonth[ym] || 0) + optHours;
      monthTotalMap[ym] = (monthTotalMap[ym] || 0) + optHours;

      candidateItems.push({ card, opt: matchedOpt });
      workingYmdSet.add(card.ymd);
      acceptedForOverlapCheck.push({
        base: card.canonical,
        baseKey: card.baseKey,
        ymd: card.ymd,
        startHour: matchedOpt.startHour,
        endHour: matchedOpt.endHour
      });
    });

    const overLimitErrors = [];
    let requiresConsent = false;
    let exceptionMonths = [];
    let releasedMonths = [];

    if (!isFullTime) {
      const mergedMonths = Array.from(new Set(periodMonths.concat(Object.keys(monthTotalMap)))).sort();
      const exRes = SvcEntryRulesOvertime.evaluateExceptionMonthRules(
        mergedMonths,
        monthTotalMap,
        overtimeConsented,
        selectedExceptionMonths,
        {
          cartHoursByMonth,
          existingSpotHoursByMonth,
          contractHoursByMonth
        }
      );
      exceptionMonths = exRes.exceptionMonths;
      releasedMonths = exRes.releasedMonths || [];
      requiresConsent = exRes.requiresConsent;
      exRes.errors.forEach(err => overLimitErrors.push(err));
    }

    return {
      acceptedItems: overLimitErrors.length > 0 ? [] : candidateItems,
      skippedItems,
      overLimitErrors,
      requiresConsent,
      exceptionMonths,
      releasedMonths
    };
  }

  function toDoctorVisibleStatus(entry) {
    return SvcEntryRulesMyPage.toDoctorVisibleStatus(entry);
  }
  function resolveWorkdayProfileSafe(licenseNo, period, holidayMapOpt) {
    return SvcEntryRulesOvertime.resolveWorkdayProfileSafe(licenseNo, period, holidayMapOpt);
  }
  function resolveMonthSpotLimit(ym, profile, defaultLimitOpt) {
    return SvcEntryRulesOvertime.resolveMonthSpotLimit(ym, profile, defaultLimitOpt);
  }
  function evaluateExceptionMonthRules(periodMonths, monthTotalsMap, overtimeConsented, selectedMonthsOpt, contextOpt) {
    return SvcEntryRulesOvertime.evaluateExceptionMonthRules(periodMonths, monthTotalsMap, overtimeConsented, selectedMonthsOpt, contextOpt);
  }
  function buildMyPageData(doctor, ssOpt, workdayProfileOpt) {
    return SvcEntryRulesMyPage.buildMyPageData(doctor, ssOpt, workdayProfileOpt);
  }

  return Object.freeze({
    toDoctorVisibleStatus,
    resolveWorkdayProfileSafe,
    resolveMonthSpotLimit,
    evaluateExceptionMonthRules,
    validateCartSubmission,
    buildMyPageData
  });
})();