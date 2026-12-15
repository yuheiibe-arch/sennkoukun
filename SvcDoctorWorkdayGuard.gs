/**
 * 役割: 医師の勤務スケジュールをもとに募集枠カードへ制約（時間帯重複・18時以降の別拠点移動不可・空き時間再計算・常勤賃金非表示）を適用する
 * 依存: 01_Util_Date.gs, 23_Svc_WorkdayProfile.gs
 */
const SvcDoctorWorkdayGuard = (() => {
  function resolveSlotStartHour(sl) {
    if (sl && sl.startHour !== undefined && sl.startHour !== null && !isNaN(Number(sl.startHour))) {
      return Number(sl.startHour);
    }
    if (sl && sl.startMin !== undefined && sl.startMin !== null && !isNaN(Number(sl.startMin))) {
      return Math.floor(Number(sl.startMin) / 60);
    }
    return 0;
  }

  function resolveSlotEndHour(sl) {
    if (sl && sl.endHour !== undefined && sl.endHour !== null && !isNaN(Number(sl.endHour))) {
      return Number(sl.endHour);
    }
    if (sl && sl.endMin !== undefined && sl.endMin !== null && !isNaN(Number(sl.endMin))) {
      return Math.ceil(Number(sl.endMin) / 60);
    }
    return 24;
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

  function buildFreeSummaryFromOptions(validOpts) {
    const hourSet = new Set();
    (validOpts || []).forEach(o => {
      UtilDate.expandWorkHours(Number(o.startHour), Number(o.endHour)).forEach(h => hourSet.add(h));
    });
    const hours = Array.from(hourSet).sort((a, b) => a - b);
    if (hours.length === 0) return '';

    const ranges = [];
    let curStart = hours[0];
    let prev = hours[0];
    for (let i = 1; i < hours.length; i++) {
      const h = hours[i];
      if (h === prev + 1 || (prev === 12 && h === 15)) {
        prev = h;
      } else {
        ranges.push(`${curStart}:00〜${prev + 1}:00`);
        curStart = h;
        prev = h;
      }
    }
    ranges.push(`${curStart}:00〜${prev + 1}:00`);
    return ranges.join(' / ');
  }

  function getDoctorWorkdayProfile(licenseNo, periodOpt, holidayMapOpt) {
    return SvcWorkdayProfile.getDoctorWorkdayProfile(licenseNo, periodOpt, holidayMapOpt);
  }

  function applyToCandidateCards(cards, profile) {
    const slotsMap = (profile && profile.ownSlotsByDate) || {};
    const showWage = profile ? Boolean(profile.showWage) : true;
    const out = [];

    (cards || []).forEach(card => {
      if (!card) return;
      const copy = Object.assign({}, card);
      copy.showWage = showWage;

      if (!showWage) {
        copy.hourlyWage = null;
        copy.minHourlyWage = null;
        copy.maxHourlyWage = null;
        copy.dailyWage = null;
        copy.maxDailyWage = null;
        copy.hourlyLabel = '';
        copy.dailyLabel = '';
      }

      const daySlots = slotsMap[copy.ymd] || [];
      const origOpts = Array.isArray(copy.options) ? copy.options : [];
      const hadInitialAvail = origOpts.some(o => o && o.available !== false);

      const nextOpts = origOpts.map(opt => {
        const oCopy = Object.assign({}, opt);
        if (!showWage) {
          oCopy.dailyWage = null;
          oCopy.hourlyWage = null;
          oCopy.minHourly = null;
          oCopy.maxHourly = null;
          oCopy.dailyLabel = '';
        }
        if (oCopy.available === false) return oCopy;

        if (daySlots.length > 0) {
          const optOverlap = daySlots.some(sl => {
            const slStartH = resolveSlotStartHour(sl);
            const slEndH = resolveSlotEndHour(sl);
            const slBase = sl.baseKey || sl.baseName || '';
            const cardBase = copy.baseKey || copy.canonical || '';
            return (
              UtilDate.hasHourOverlap(slStartH, slEndH, oCopy.startHour, oCopy.endHour) ||
              hasCrossBaseTransferConflict(cardBase, oCopy.startHour, oCopy.endHour, slBase, slStartH, slEndH)
            );
          });
          if (optOverlap) {
            oCopy.available = false;
            oCopy.blockedByOwnSchedule = true;
          }
        }
        return oCopy;
      });

      const validOpts = nextOpts.filter(o => o && o.available !== false);
      if (hadInitialAvail && validOpts.length === 0) {
        return;
      }

      copy.options = nextOpts;
      copy.blockedByOwnSchedule = false;
      if (daySlots.length > 0 && validOpts.length > 0) {
        const updatedSummary = buildFreeSummaryFromOptions(validOpts);
        if (updatedSummary) copy.freeSummary = updatedSummary;
      }

      out.push(copy);
    });

    return out;
  }

  return Object.freeze({
    resolveSlotStartHour,
    resolveSlotEndHour,
    getDoctorWorkdayProfile,
    applyToCandidateCards
  });
})();