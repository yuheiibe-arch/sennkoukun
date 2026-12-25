/**
 * 役割: 定期非常勤・スポット医師の月間お申し込み制限（原則80h以内／指定例外月は86h未満・前後月80hロック）の判定
 * 依存するファイル: 00_Config.gs, 01_Util_Text.gs, SvcDoctorWorkdayGuard.gs
 */
const SvcEntryRulesOvertime = (() => {
  const BASE_LIMIT_HOURS = 80;
  const EXCEPTION_LESS_THAN_HOURS = 86; // 86時間未満（total < 86）
  const EXCEPTION_LIMIT_HOURS = 85;     // マイページ等の互換表示用上限（最大85h）
  const MAX_EXCEPTION_MONTHS = 2;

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

  function resolveMonthSpotLimit(ym, profile, defaultLimitOpt) {
    const isFullTime = Boolean(profile && profile.isFullTime);
    if (isFullTime) return null;
    const defaultLimit = Number(defaultLimitOpt || (Config && Config.RULES && Config.RULES.MONTHLY_LIMIT_HOURS) || BASE_LIMIT_HOURS);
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

  function areMonthsAdjacent(ymA, ymB) {
    if (!ymA || !ymB) return false;
    const pA = String(ymA).split('-').map(Number);
    const pB = String(ymB).split('-').map(Number);
    if (pA.length !== 2 || pB.length !== 2) return false;
    return Math.abs((pA[0] * 12 + pA[1]) - (pB[0] * 12 + pB[1])) === 1;
  }

  /**
   * お申し込み制限の検証：
   * ・原則：月80時間以内（休憩除く）
   * ・指定例外月：半期最大2か月まで、月86時間未満（total < 86）
   * ・例外月の前後の月は必ず80時間以内（連続指定不可）
   * ・contextOpt.cartHoursByMonth 指定時は、今回新規に応募する枠がある月（cartHours > 0）のみ上限エラーを検証する
   */
  function evaluateExceptionMonthRules(periodMonths, monthTotalsMap, overtimeConsented, selectedMonthsOpt, contextOpt) {
    const months = Array.isArray(periodMonths) && periodMonths.length > 0
      ? periodMonths.slice().sort()
      : Object.keys(monthTotalsMap || {}).sort();

    const hasCartScope = Boolean(contextOpt && contextOpt.cartHoursByMonth);
    const cartByYm = (contextOpt && contextOpt.cartHoursByMonth) || {};
    const existingSpotByYm = (contextOpt && contextOpt.existingSpotHoursByMonth) || {};
    const contractByYm = (contextOpt && contextOpt.contractHoursByMonth) || {};

    const rows = months.map(ym => {
      const total = Number((monthTotalsMap && monthTotalsMap[ym]) || 0);
      const cartH = hasCartScope ? Number(cartByYm[ym] || 0) : total;
      const exSpotH = Number(existingSpotByYm[ym] || 0);
      const contractH = Number(contractByYm[ym] || 0);
      return {
        ym,
        total,
        cartHours: cartH,
        hasCommittedSpotOver80: hasCartScope && exSpotH > 0 && (contractH + exSpotH) > BASE_LIMIT_HOURS,
        isOver80: total > BASE_LIMIT_HOURS,
        isAtOrOver86: total >= EXCEPTION_LESS_THAN_HOURS
      };
    });

    const activeOver80Months = rows
      .filter(r => (hasCartScope ? r.cartHours > 0 : true) && r.isOver80)
      .map(r => r.ym);

    const rawSelected = Array.isArray(selectedMonthsOpt)
      ? Array.from(new Set(selectedMonthsOpt.map(s => UtilText.cleanText(s)).filter(Boolean))).sort()
      : (overtimeConsented ? activeOver80Months : []);

    const errors = [];
    let requiresConsent = false;

    if (rawSelected.length > MAX_EXCEPTION_MONTHS) {
      errors.push(`例外枠（86時間未満）の指定は半期で最大${MAX_EXCEPTION_MONTHS}か月までです`);
    }
    for (let i = 0; i < rawSelected.length - 1; i++) {
      if (areMonthsAdjacent(rawSelected[i], rawSelected[i + 1])) {
        errors.push('例外指定した月の前後の月は80時間以内に制限されるため、連続する月を指定することはできません');
        break;
      }
    }

    const releasedSet = new Set(overtimeConsented ? rawSelected : []);
    const activeExceptionSources = new Set(releasedSet);
    rows.forEach(r => {
      if (r.hasCommittedSpotOver80) activeExceptionSources.add(r.ym);
    });

    rows.forEach(r => {
      // 今回カートで1枠も応募していない月（第5週で定期契約単独80h超の月など）は送信ブロック対象にしない
      if (hasCartScope && r.cartHours <= 0) return;

      const mNum = Number(String(r.ym).split('-')[1] || 0);
      const label = mNum ? `${mNum}月` : r.ym;

      if (releasedSet.has(r.ym)) {
        const adjCommitted = Array.from(activeExceptionSources).find(sel => sel !== r.ym && areMonthsAdjacent(sel, r.ym));
        if (adjCommitted) {
          const adjNum = Number(String(adjCommitted).split('-')[1] || 0);
          errors.push(`${label}：隣接する${adjNum}月がすでに80時間超のため例外指定できません（現在${r.total}時間）`);
        } else if (r.isAtOrOver86) {
          errors.push(`${label}：お申し込み上限の86時間未満を超えています（現在${r.total}時間）。日程を調整いただくか、ご不明な点はドクターサイトよりお問い合わせください`);
        }
      } else if (r.isOver80) {
        const adj = Array.from(activeExceptionSources).find(sel => sel !== r.ym && areMonthsAdjacent(sel, r.ym));
        if (adj) {
          const adjNum = Number(String(adj).split('-')[1] || 0);
          errors.push(`${label}：${adjNum}月が上限解放（80時間超）中のため当月は80時間以内の制限対象です（現在${r.total}時間）`);
        } else if (!overtimeConsented || activeExceptionSources.size < MAX_EXCEPTION_MONTHS) {
          requiresConsent = true;
          errors.push(`${label}：月80時間を超えています（現在${r.total}時間）。日程を減らすか例外月（86時間未満）に指定してください`);
        } else {
          errors.push(`${label}：お申し込み制限（80時間以内）を超えています（現在${r.total}時間）。日程を減らして調整してください`);
        }
      }
    });

    return {
      exceptionMonths: activeOver80Months,
      releasedMonths: Array.from(releasedSet),
      requiresConsent,
      errors
    };
  }

  return Object.freeze({
    BASE_LIMIT_HOURS,
    EXCEPTION_LESS_THAN_HOURS,
    EXCEPTION_LIMIT_HOURS,
    MAX_EXCEPTION_MONTHS,
    resolveWorkdayProfileSafe,
    resolveMonthSpotLimit,
    evaluateExceptionMonthRules
  });
})();