/**
 * 時給・日給一覧ポップアップ用データ取得API
 * ・未認証または常勤医師からの呼び出し時は時給データを一切返さない
 * ・非常勤医師のみ対象期の時給マスタ表と拠点マスタから一覧用データを返す（ScriptCache対応）
 */
function api_getWageMasterPopupData(sessionToken, clientToken) {
  try {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const ctx = SvcSlots.getCurrentContext();
    const period = ctx.period;

    if (typeof SvcDoctorWorkdayGuard !== 'undefined' && typeof SvcDoctorWorkdayGuard.getDoctorWorkdayProfile === 'function') {
      const profile = SvcDoctorWorkdayGuard.getDoctorWorkdayProfile(doctor.licenseNo, period);
      if (profile && (profile.isFullTime || profile.showWage === false)) {
        return { ok: false, forbiddenForFullTime: true, rows: [], message: '常勤医師さまは時給表示の対象外です。' };
      }
    }

    const cacheKey = `WAGE_POPUP_V2_${period.fiscalYear}_${period.term}`;
    const cache = CacheService.getScriptCache();

    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && parsed.ok && Array.isArray(parsed.rows)) {
          return parsed;
        }
      }
    } catch (e) {}

    const baseInfo = RepoMaster.loadBases(ctx.ss);
    const wageRes = RepoMaster.loadWageTable(period, baseInfo, ctx.ss);

    const byNameDept = wageRes.byNameDept || {};
    const byClinicIdDept = wageRes.byClinicIdDept || {};
    const dualDeptPediatricOnly = ['北葛西', '亀有'];

    const rows = (baseInfo.bases || [])
      .filter(b => {
        if (!b || !b.canonical) return false;
        if (dualDeptPediatricOnly.indexOf(b.canonical) !== -1 && b.dept !== '小児科') {
          return false;
        }
        return true;
      })
      .map(b => {
        const rates =
          byNameDept[b.baseKey] ||
          (b.clinicNo ? byClinicIdDept[`${b.clinicNo}__${b.dept}`] : null) ||
          null;

        return {
          baseKey: b.baseKey,
          name: b.canonical,
          dept: b.dept,
          area: b.area,
          group: b.group,
          pref: b.pref,
          closeHour: b.closeHour,
          rates: rates ? {
            wd:  { am: Number(rates.wd.am) || 0,  pm: Number(rates.wd.pm) || 0,  nt: Number(rates.wd.nt) || 0 },
            sat: { am: Number(rates.sat.am) || 0, pm: Number(rates.sat.pm) || 0, nt: Number(rates.sat.nt) || 0 },
            hol: { am: Number(rates.hol.am) || 0, pm: Number(rates.hol.pm) || 0, nt: Number(rates.hol.nt) || 0 }
          } : null
        };
      })
      .filter(r => Boolean(r.rates));

    const result = {
      ok: true,
      sheetName: wageRes.sheetName || '',
      periodLabel: period.periodLabel || '',
      warning: wageRes.warning || '',
      rows
    };

    try {
      const jsonStr = JSON.stringify(result);
      if (jsonStr.length < 95000) {
        cache.put(cacheKey, jsonStr, 600);
      }
    } catch (e) {}

    return result;
  } catch (e) {
    return { ok: false, message: e && e.message ? e.message : '時給マスタの取得に失敗しました' };
  }
}