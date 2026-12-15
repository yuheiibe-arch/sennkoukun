/**
 * 役割: 動的に検出された期別アーカイブシート（20XX上期 / 20XX下期）のエリア別・医師別集計と管理画面API
 * 依存: SvcArchivePeriodsRepo.gs, 01_Util_Date.gs, 10_Repo_Master.gs
 */
const SvcArchiveConfirmPeriods = (() => {
  const SHIFT_TIME_RE = /(\d{1,2})(?:[:：](\d{2}))?\s*[～~〜\-－−ーｰ\u2010-\u2015\u2212]\s*(\d{1,2})(?:[:：](\d{2}))?/g;
  const AREA_ORDER = ['東京', '神奈川', '千葉', '埼玉', '大阪'];

  function calcNetWorkHours(sH, eH) {
    if (typeof UtilDate !== 'undefined' && typeof UtilDate.expandWorkHours === 'function') {
      const arr = UtilDate.expandWorkHours(sH, eH);
      if (arr && arr.length > 0) return arr.length;
    }
    let h = 0;
    for (let cur = sH; cur < eH; cur++) {
      if (cur >= 13 && cur < 15) continue;
      h++;
    }
    return Math.max(0, h);
  }

  function parseShiftCell(rawCell) {
    const text = String(rawCell || '').trim().normalize('NFKC');
    if (!text || text === '休' || text === '-' || text.includes('MQC')) {
      return { hours: 0, slots: 0 };
    }
    let hours = 0;
    let slots = 0;

    text.split(/\r?\n/).forEach(rawLine => {
      const line = rawLine.trim();
      if (!line || line === '休' || line === '-' || line.includes('MQC')) return;

      if (typeof SvcWeeklyPatternParser !== 'undefined' && typeof SvcWeeklyPatternParser.parseTimeSpan === 'function') {
        const sp = SvcWeeklyPatternParser.parseTimeSpan(line);
        if (sp && sp.endHour > sp.startHour) {
          hours += calcNetWorkHours(sp.startHour, sp.endHour);
          slots += 1;
          return;
        }
      }

      SHIFT_TIME_RE.lastIndex = 0;
      let m;
      while ((m = SHIFT_TIME_RE.exec(line)) !== null) {
        const sH = Number(m[1]);
        const eH = Number(m[3]) + (Number(m[4] || 0) > 0 ? 1 : 0);
        if (eH > sH) {
          hours += calcNetWorkHours(sH, eH);
          slots += 1;
        }
      }
    });
    return { hours, slots };
  }

  function normalizeAreaName(rawArea, baseName, baseInfo) {
    const s = String(rawArea || '').trim();
    if (/大阪|関西|兵庫|京都|奈良|滋賀|和歌山/.test(s)) return '大阪';
    if (/神奈川/.test(s)) return '神奈川';
    if (/千葉/.test(s)) return '千葉';
    if (/埼玉/.test(s)) return '埼玉';
    if (/東京/.test(s)) return '東京';

    const bText = String(baseName || '').trim();
    if (/西梅田|梅田|高槻|大阪|心斎橋|難波|天王寺|関西/.test(bText)) return '大阪';
    if (/横浜|川崎|武蔵小杉|海老名|辻堂|橋本|神奈川|トレッサ|溝の口/.test(bText)) return '神奈川';
    if (/柏|流山|稲毛|千葉|船橋|市川|松戸|津田沼|ニュータウン/.test(bText)) return '千葉';
    if (/川口|浦和|大宮|越谷|レイクタウン|所沢|埼玉|志木/.test(bText)) return '埼玉';

    if (baseInfo && typeof baseInfo.resolveBaseKey === 'function' && bText) {
      const bKey = baseInfo.resolveBaseKey(bText, '小児科');
      const bObj = bKey && baseInfo.baseByKey ? baseInfo.baseByKey[bKey] : null;
      if (bObj && bObj.area) {
        if (/大阪|関西/.test(bObj.area)) return '大阪';
        if (/神奈川/.test(bObj.area)) return '神奈川';
        if (/千葉/.test(bObj.area)) return '千葉';
        if (/埼玉/.test(bObj.area)) return '埼玉';
      }
    }
    return '東京';
  }

  function getPeriodArchiveSummary(periodSheetName) {
    const sheetName = String(periodSheetName || '').trim();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(sheetName);
    let filterOnConfirm = false;

    if (!sh || sh.getLastRow() < 5) {
      const confirmSh = ss.getSheetByName('先行応募確認');
      if (confirmSh && confirmSh.getLastRow() >= 5) {
        sh = confirmSh;
        filterOnConfirm = true;
      }
    }

    const areaMap = {};
    AREA_ORDER.forEach(a => { areaMap[a] = { area: a, hours: 0, slots: 0, doctorSet: new Set() }; });
    const doctorMap = {};

    if (!sh || sh.getLastRow() < 5) {
      return {
        ok: true,
        sheetName,
        sourceLabel: '該当データなし',
        totalHours: 0,
        totalSlots: 0,
        doctorCount: 0,
        areas: AREA_ORDER.map(a => ({ area: a, hours: 0, slots: 0, doctorCount: 0 })),
        doctors: []
      };
    }

    const baseInfo = (typeof RepoMaster !== 'undefined' && typeof RepoMaster.loadBases === 'function')
      ? RepoMaster.loadBases(ss)
      : null;

    const vals = sh.getDataRange().getDisplayValues();
    const [areaRow = [], baseRow = [], medIds = [], names = []] = vals;
    let totalHours = 0;
    let totalSlots = 0;

    for (let r = 4; r < vals.length; r++) {
      const ymd = SvcArchivePeriodsRepo.toYmdSafe(vals[r][0]);
      if (!ymd) continue;
      if (filterOnConfirm && SvcArchivePeriodsRepo.resolvePeriodName(ymd) !== sheetName) continue;

      for (let c = 3; c < vals[r].length; c++) {
        const parsed = parseShiftCell(vals[r][c]);
        if (parsed.hours <= 0 && parsed.slots <= 0) continue;

        const docName = String(names[c] || '').trim() || `医籍:${String(medIds[c] || '').trim() || (c + 1)}列`;
        const area = normalizeAreaName(areaRow[c], baseRow[c], baseInfo);

        totalHours += parsed.hours;
        totalSlots += parsed.slots;

        if (!areaMap[area]) areaMap[area] = { area, hours: 0, slots: 0, doctorSet: new Set() };
        areaMap[area].hours += parsed.hours;
        areaMap[area].slots += parsed.slots;
        areaMap[area].doctorSet.add(docName);

        if (!doctorMap[docName]) {
          doctorMap[docName] = {
            name: docName,
            medId: String(medIds[c] || '').trim(),
            area,
            dept: '小児科',
            hours: 0,
            slots: 0
          };
        }
        doctorMap[docName].hours += parsed.hours;
        doctorMap[docName].slots += parsed.slots;
      }
    }

    return {
      ok: true,
      sheetName,
      sourceLabel: filterOnConfirm ? `先行応募確認（${sheetName}分）` : `アーカイブ「${sheetName}」`,
      totalHours,
      totalSlots,
      doctorCount: Object.keys(doctorMap).length,
      areas: AREA_ORDER.map(a => ({
        area: a,
        hours: areaMap[a].hours,
        slots: areaMap[a].slots,
        doctorCount: areaMap[a].doctorSet.size
      })),
      doctors: Object.values(doctorMap)
        .sort((a, b) => b.hours - a.hours)
        .map(d => ({
          ...d,
          monthlyAvgHours: Number((d.hours / 6).toFixed(1))
        }))
    };
  }

  return Object.freeze({ getPeriodArchiveSummary });
})();

/** 管理画面API: 利用可能な期（20XX上期 / 20XX下期）一覧を動的取得 */
function admin_listArchivePeriods(adminKey) {
  if (typeof AdminWeb !== 'undefined' && typeof AdminWeb.assertAdminAccess === 'function') {
    AdminWeb.assertAdminAccess(adminKey);
  }
  return { ok: true, periods: SvcArchivePeriodsRepo.listAvailablePeriods() };
}

/** 管理画面API: 指定された期の集計データを取得 */
function admin_getArchivePeriodSummary(periodSheetName, adminKey) {
  if (typeof AdminWeb !== 'undefined' && typeof AdminWeb.assertAdminAccess === 'function') {
    AdminWeb.assertAdminAccess(adminKey);
  }
  return SvcArchiveConfirmPeriods.getPeriodArchiveSummary(periodSheetName);
}

/** エディタから手動実行するとき用の動的アーカイブ振り分け関数 */
function runDynamicArchiveFromConfirm() {
  const res = SvcArchivePeriodsRepo.archiveFromConfirmSheet({ removeFromSource: false });
  Logger.log('動的アーカイブ完了: %s', JSON.stringify(res));
  return res;
}