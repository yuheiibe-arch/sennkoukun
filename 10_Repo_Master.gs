/**
 * 役割: 拠点マスタ・時給マスタ・拠点アクセス・拠点座標キャッシュの読み込みと更新
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_SheetInit.gs
 */
const RepoMaster = (() => {
  function readLocalAccessMap(ss) {
    const sh = ss.getSheetByName(Config.SHEETS.ACCESS);
    const map = {};
    if (!sh || sh.getLastRow() < 2) return map;
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().forEach(([name, kana, url]) => {
      const c = UtilText.cleanText(name);
      if (c) map[c] = { kana: UtilText.cleanText(kana), accessUrl: UtilText.cleanAccessUrl(url) };
    });
    return map;
  }

  function readCoordsMap(ss) {
    const sh = ss.getSheetByName(Config.SHEETS.COORDS);
    const map = {};
    if (!sh || sh.getLastRow() < 2) return map;
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(([name, addr, lat, lng]) => {
      const c = UtilText.cleanText(name);
      if (c && lat !== '' && lng !== '' && !isNaN(Number(lat)) && !isNaN(Number(lng))) {
        map[c] = { address: UtilText.cleanText(addr), lat: Number(lat), lng: Number(lng) };
      }
    });
    return map;
  }

  function syncBaseCoordinates(bases, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.COORDS);
    if (!sh) return { updated: 0 };

    const existing = readCoordsMap(ss);
    const seen = new Set();
    const rows = [];
    let updated = 0;
    const nowStr = UtilDate.nowTimestamp();

    bases.forEach(b => {
      if (seen.has(b.canonical)) return;
      seen.add(b.canonical);
      if (!b.address) return;

      const cur = existing[b.canonical];
      if (cur && cur.address === b.address) {
        rows.push([b.canonical, cur.address, cur.lat, cur.lng, nowStr]);
        return;
      }
      try {
        Utilities.sleep(150);
        const geo = Maps.newGeocoder().setLanguage('ja').setRegion('jp').geocode(b.address);
        if (geo && geo.status === 'OK' && geo.results && geo.results.length > 0) {
          const loc = geo.results[0].geometry.location;
          rows.push([b.canonical, b.address, loc.lat, loc.lng, nowStr]);
          updated++;
        }
      } catch (e) {
        if (cur) rows.push([b.canonical, cur.address, cur.lat, cur.lng, nowStr]);
      }
    });

    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
    if (rows.length > 0) sh.getRange(2, 1, rows.length, 5).setValues(rows);
    return { updated, total: rows.length };
  }

  function loadBases(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const res = SheetResolver.resolveGeneralMaster(cfg[Config.SETTING_KEYS.URL_BASE_MASTER], Config.EXTERNAL_SCHEMA.BASE_MASTER);
    if (!res.ok) throw new Error(`拠点マスタ読込エラー: ${res.reason}`);

    const accessMap = readLocalAccessMap(ss);
    const coordsMap = readCoordsMap(ss);
    const vals = res.sheet.getDataRange().getDisplayValues();
    const col = res.layout.colMap;
    const varCols = res.layout.multiColMap.variants || [];

    const bases = [];
    const baseByKey = {};
    const variantToCanonical = {};

    for (let r = res.layout.headerRowIndex + 1; r < vals.length; r++) {
      const row = vals[r];
      const canonical = UtilText.cleanText(row[col.canonical]);
      if (!canonical || Config.RULES.EXCLUDED_BASES.includes(canonical)) continue;

      const dept = UtilText.cleanText(row[col.dept]) || '小児科';
      const area = UtilText.cleanText(row[col.area]);
      if (!Config.RULES.AREAS.includes(area) || !Config.RULES.DEPARTMENTS.includes(dept)) continue;

      const group = UtilText.cleanText(row[col.group]);
      const pref = UtilText.toPrefectureLabel(group);
      const openDate = UtilDate.toYmd(row[col.openDate]);
      const rawNo = col.clinicNo !== undefined ? UtilText.cleanText(row[col.clinicNo]) : '';
      const clinicNo = rawNo && !isNaN(Number(rawNo)) ? String(Math.trunc(Number(rawNo))) : '';
      const address = col.address !== undefined ? UtilText.cleanText(row[col.address]) : '';
      const closeHour = Config.RULES.EARLY_CLOSE_BASES.includes(canonical)
        ? Config.RULES.CLOSE_HOUR_EARLY
        : Config.RULES.CLOSE_HOUR_DEFAULT;

      const acc = accessMap[canonical] || { kana: '', accessUrl: '' };
      const coord = coordsMap[canonical] || null;
      const baseKey = `${canonical}__${dept}`;
      const displayName = Config.RULES.DUAL_DEPT_BASES.includes(canonical) ? `${canonical}（${dept}）` : canonical;

      const baseObj = {
        baseKey, canonical, dept, displayName, area, group, pref,
        openDate, openYm: openDate ? openDate.slice(0, 7) : '',
        clinicNo, address, closeHour,
        kana: acc.kana || canonical,
        accessUrl: acc.accessUrl || '',
        lat: coord ? coord.lat : null,
        lng: coord ? coord.lng : null
      };

      bases.push(baseObj);
      baseByKey[baseKey] = baseObj;

      variantToCanonical[UtilText.normalizeKey(canonical)] = canonical;
      varCols.forEach(cIdx => {
        const vNorm = UtilText.normalizeKey(row[cIdx]);
        if (vNorm) variantToCanonical[vNorm] = canonical;
        const stripped = UtilText.cleanText(row[cIdx])
          .replace(/^\d+\./, '')
          .replace(/\([A-Za-z0-9]+\)$/, '');
        const sNorm = UtilText.normalizeKey(stripped);
        if (sNorm) variantToCanonical[sNorm] = canonical;
      });
    }

    function resolveBaseKey(rawText, fallbackDept) {
      const clean = UtilText.cleanText(rawText);
      if (!clean) return null;

      let explicitDept = '';
      if (clean.includes('内科')) explicitDept = '内科';
      else if (clean.includes('小児科')) explicitDept = '小児科';

      const norm = UtilText.normalizeKey(clean);
      const withoutDept = UtilText.normalizeKey(clean.replace(/小児科|内科/g, ''));
      let canonical = variantToCanonical[norm] || variantToCanonical[withoutDept] || null;

      // 表記揺れ未登録の略称（天美⇔セブンパーク天美、あべの⇔あべのキューズ、豊中⇔豊中駅前など）の一意解決
      if (!canonical && withoutDept && withoutDept.length >= 2) {
        const matchedCanonicals = Array.from(new Set(
          bases
            .filter(b => {
              const cn = UtilText.normalizeKey(b.canonical);
              return cn && (cn.includes(withoutDept) || withoutDept.includes(cn));
            })
            .map(b => b.canonical)
        ));
        if (matchedCanonicals.length === 1) {
          canonical = matchedCanonicals[0];
        }
      }
      if (!canonical) return null;

      const targetDept = explicitDept || UtilText.cleanText(fallbackDept) || '小児科';
      const exactKey = `${canonical}__${targetDept}`;
      if (baseByKey[exactKey]) return exactKey;
      if (!Config.RULES.DUAL_DEPT_BASES.includes(canonical)) {
        const single = bases.find(b => b.canonical === canonical);
        return single ? single.baseKey : null;
      }
      return null;
    }

    return { bases, baseByKey, resolveBaseKey };
  }

  function loadWageTable(period, baseInfo, ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const url = cfg[Config.SETTING_KEYS.URL_WAGE_MASTER];
    const schema = Config.EXTERNAL_SCHEMA.WAGE_MASTER;

    let res = SheetResolver.resolvePeriodMaster(url, 'WAGE_MASTER', period.fiscalYear, period.term, schema);
    let fallbackWarning = '';
    if (!res.ok) {
      const fb = SheetResolver.resolveGeneralMaster(url, { sheetKeywords: ['時給'], columns: schema.columns });
      if (fb.ok) {
        res = fb;
        fallbackWarning = `対象期(${period.fiscalYear}${period.term})の時給シートが未作成のため「${fb.sheetName}」を参照しました`;
      } else {
        return { byClinicIdDept: {}, byNameDept: {}, sheetName: '', warning: res.reason };
      }
    }

    const vals = res.sheet.getDataRange().getValues();
    const col = res.layout.colMap;
    const byClinicIdDept = {};
    const byNameDept = {};
    const toNum = v => {
      const n = Number(String(v).replace(/[,¥￥\s]/g, ''));
      return isNaN(n) || n <= 0 ? 0 : n;
    };

    for (let r = res.layout.headerRowIndex + 1; r < vals.length; r++) {
      const row = vals[r];
      const rawName = UtilText.cleanText(row[col.baseName]);
      const dept = UtilText.cleanText(row[col.dept]) || '小児科';
      if (!rawName) continue;

      const rates = {
        wd:  { am: toNum(row[col.wdAm]),  pm: toNum(row[col.wdPm]),  nt: toNum(row[col.wdNt]) },
        sat: { am: toNum(row[col.satAm]), pm: toNum(row[col.satPm]), nt: toNum(row[col.satNt]) },
        hol: { am: toNum(row[col.holAm]), pm: toNum(row[col.holPm]), nt: toNum(row[col.holNt]) }
      };
      if (!rates.wd.am && !rates.sat.am && !rates.hol.am) continue;

      const rawId = col.clinicId !== undefined ? UtilText.cleanText(row[col.clinicId]) : '';
      if (rawId && !isNaN(Number(rawId))) {
        byClinicIdDept[`${Math.trunc(Number(rawId))}__${dept}`] = rates;
      }
      const resolvedKey = baseInfo ? baseInfo.resolveBaseKey(rawName, dept) : null;
      const key = resolvedKey || `${rawName}__${dept}`;
      byNameDept[key] = rates;
    }

    return { byClinicIdDept, byNameDept, sheetName: res.sheetName, warning: fallbackWarning };
  }

  return Object.freeze({
    syncBaseCoordinates,
    loadBases,
    loadWageTable
  });
})();