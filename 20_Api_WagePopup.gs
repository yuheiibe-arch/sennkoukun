/**
 * 時給・日給一覧ポップアップ用データ取得API
 * 対象期の時給マスタ表と拠点マスタから一覧用データを生成する（ScriptCacheで高速化）
 */
function api_getWageMasterPopupData(sessionToken, clientToken) {
  try {
    if (typeof SvcAuth !== 'undefined' && typeof SvcAuth.requireSession === 'function') {
      const auth = SvcAuth.requireSession(sessionToken, clientToken);
      if (auth && auth.ok === false) {
        return { ok: false, message: auth.message || 'セッションが無効です' };
      }
    }

    const ctx = SvcSlots.getCurrentContext();
    const period = ctx.period;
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
    } catch (e) {
      // キャッシュ読込失敗時は通常生成へ進む
    }

    const baseInfo = RepoMaster.loadBases();
    const wageRes = RepoMaster.loadWageTable(period, baseInfo);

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
    } catch (e) {
      // キャッシュ保存サイズ超過時は無視
    }

    return result;
  } catch (e) {
    return { ok: false, message: e && e.message ? e.message : '時給マスタの取得に失敗しました' };
  }
}