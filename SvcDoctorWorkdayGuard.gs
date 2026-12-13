/**
 * 役割: 医師プロフィール取得と候補カードへの勤務時間帯ブロック／常勤時給非表示適用
 * 依存: SvcWorkdayParser.gs, SvcWorkdaySource.gs
 */
const SvcDoctorWorkdayGuard = (() => {
  function getDoctorWorkdayProfile(licenseNo, yearStr, offerRefDate, holidayMapOpt) {
    return SvcWorkdaySource.loadDoctorProfile(licenseNo, yearStr, offerRefDate, holidayMapOpt);
  }

  function applyToCandidateCards(cards, profile) {
    const slotsMap = (profile && profile.ownSlotsByDate) || {};
    const showWage = profile ? Boolean(profile.showWage) : true;

    return (cards || []).map(card => {
      const copy = Object.assign({}, card);
      copy.showWage = showWage;
      if (!showWage) {
        copy.hourlyWage = null;
        copy.minHourlyWage = null;
        copy.maxHourlyWage = null;
        copy.dailyWage = null;
        copy.maxDailyWage = null;
        if (Array.isArray(copy.options)) {
          copy.options = copy.options.map(opt => Object.assign({}, opt, { dailyWage: null }));
        }
      }

      const daySlots = slotsMap[copy.ymd] || [];
      const cStart = Number(copy.startHour || 0) * 60;
      const cEnd = Number(copy.endHour || 24) * 60;
      const overlapOwn = daySlots.some(sl => Math.max(sl.startMin, cStart) < Math.min(sl.endMin, cEnd));

      if (overlapOwn) {
        copy.blockedByOwnSchedule = true;
        copy.blockReason = '自身の勤務時間帯と重複';
        if (Array.isArray(copy.options)) {
          copy.options = copy.options.map(opt => {
            const oStart = Number(opt.startHour !== undefined ? opt.startHour : copy.startHour || 0) * 60;
            const oEnd = Number(opt.endHour !== undefined ? opt.endHour : copy.endHour || 24) * 60;
            const optOverlap = daySlots.some(sl => Math.max(sl.startMin, oStart) < Math.min(sl.endMin, oEnd));
            return Object.assign({}, opt, {
              available: opt.available !== false && !optOverlap,
              blockedByOwnSchedule: optOverlap
            });
          });
        }
      }

      return copy;
    });
  }

  return {
    getDoctorWorkdayProfile,
    applyToCandidateCards
  };
})();