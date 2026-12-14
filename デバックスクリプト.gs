/**
 * 【使い捨て・検証用】先行応募確認シートの期別集計（バイネーム・エリア別）および医師別シフト表集計
 * ※確認・検証が終わったら本ファイルごと削除してください。
 */
const DebugConfirmHistoryDisposable = (() => {
  const KANSAI_KEYWORDS = [
    '東岸和田', '阿波座', '天美', '堺鉄砲町', '長吉長原',
    '鶴見緑地', '豊中', '今里', '千里丘', 'あべの'
  ];

  const MASTER_LOCATIONS = [
    '西葛西', '北葛西', '代官山', '亀有', '柏の葉', '錦糸町', '武蔵小杉', '東品川',
    '志木', '越谷レイクタウン', '武蔵小山', '光が丘', '板橋', '川口', '流山おおたかの森',
    '八千代緑が丘', '南浦和', '西新井', '天王町', '草加松原', '東雲', '海老名', '茅ヶ崎',
    '千葉ニュータウン中央', '小田栄', '川越', '新鎌ケ谷', '国立', '稲毛海岸', '所沢',
    '東戸塚', '東岸和田', '相模原', '高田', '阿波座', '村上', '天美', '新百合ヶ丘',
    '堺鉄砲町', '長吉長原', '北綾瀬', '与野', '鶴見緑地', '豊中', '武蔵境', '用賀',
    '今里', '二和向台', '千里丘', '相模大野', 'つくば', '妙典', 'あべのキューズ',
    '宮前平', '幕張ベイパーク', '新浦安', '国分寺', '吉川美南',
    '流山', '八千代', '千葉NT', '千葉ニュータウン', '長原', 'あべの', '越谷', '新鎌', '18'
  ];

  function resolveLocKey(rawLocation) {
    let loc = String(rawLocation || '').replace(/【|】/g, '').replace(/[（\(].*?[）\)]/g, '').trim();
    if (!loc) return '';
    if (loc.indexOf('MQC') !== -1) return 'MQC';

    let bestMatch = '';
    let lastIdx = -1;
    MASTER_LOCATIONS.forEach(k => {
      if (k === '18' && !/\b18\b/.test(loc) && loc !== '18') return;
      const idx = loc.lastIndexOf(k);
      if (idx > lastIdx || (idx !== -1 && idx === lastIdx && k.length > bestMatch.length)) {
        lastIdx = idx;
        bestMatch = k;
      }
    });
    if (bestMatch) loc = bestMatch;

    if (loc.indexOf('流山') !== -1) loc = '流山おおたかの森';
    if (loc.indexOf('八千代') !== -1) loc = '八千代緑が丘';
    if (loc.indexOf('千葉NT') !== -1 || loc.indexOf('千葉ニュータウン') !== -1) loc = '千葉ニュータウン中央';
    if (loc.indexOf('長原') !== -1 && loc.indexOf('長吉') === -1) loc = '長吉長原';
    if (loc === 'あべの') loc = 'あべのキューズ';
    if (loc === '越谷') loc = '越谷レイクタウン';
    if (loc.indexOf('新鎌') !== -1) loc = '新鎌ケ谷';
    if (loc === '18' || loc === '18.') loc = '西新井';
    return loc;
  }

  function resolveArea(rawArea, locKey, lineText) {
    const combined = [rawArea, locKey, lineText].map(s => String(s || '').trim()).join(' ');
    if (KANSAI_KEYWORDS.some(k => combined.indexOf(k) !== -1) || combined.indexOf('大阪') !== -1 || combined.indexOf('関西') !== -1) {
      return '大阪';
    }
    if (combined.indexOf('神奈川') !== -1 || /茅ヶ崎|天王町|相模原|海老名|相模大野|東戸塚|新百合ヶ丘|武蔵小杉/.test(combined)) return '神奈川';
    if (combined.indexOf('千葉') !== -1 || /柏の葉|新鎌ケ谷|稲毛海岸|八千代緑が丘|流山おおたかの森|千葉ニュータウン中央|二和向台|幕張ベイパーク|新浦安|妙典/.test(combined)) return '千葉';
    if (combined.indexOf('埼玉') !== -1 || /越谷レイクタウン|草加松原|南浦和|川口|川越|所沢|与野|吉川美南/.test(combined)) return '埼玉';
    return '東京';
  }

  function runPreviewConfirmHistoryByPeriod() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('先行応募確認');
    const periodKeys = ['2026年度上期', '2026年度下期', '2027年度上期'];
    const periods = {};
    periodKeys.forEach(k => {
      periods[k] = {
        key: k,
        label: k,
        totalConfirmedHours: 0,
        totalSlotCount: 0,
        doctorHoursMap: {},
        doctorSlotsMap: {},
        areaHoursMap: { '東京': 0, '神奈川': 0, '千葉': 0, '埼玉': 0, '大阪': 0 }
      };
    });

    if (!sh || sh.getLastRow() < 5) {
      Logger.log('「先行応募確認」シートにデータがありません。');
      return { periods };
    }

    const vals = sh.getDataRange().getDisplayValues();
    const areaRow = vals[0] || [];
    const baseRow = vals[1] || [];
    const medIds = vals[2] || [];
    const names = vals[3] || [];

    for (let r = 4; r < vals.length; r++) {
      const ymd = UtilDate.toYmd(String(vals[r][0] || '').trim());
      if (!ymd) continue;

      const m = Number(ymd.slice(5, 7));
      const y = Number(ymd.slice(0, 4));
      const isUpper = m >= 4 && m <= 9;
      const fy = m >= 4 ? y : y - 1;
      const pKey = `${fy}年度${isUpper ? '上期' : '下期'}`;

      if (!periods[pKey]) {
        periods[pKey] = {
          key: pKey,
          label: pKey,
          totalConfirmedHours: 0,
          totalSlotCount: 0,
          doctorHoursMap: {},
          doctorSlotsMap: {},
          areaHoursMap: { '東京': 0, '神奈川': 0, '千葉': 0, '埼玉': 0, '大阪': 0 }
        };
      }

      for (let c = 3; c < vals[r].length; c++) {
        const cell = String(vals[r][c] || '').trim();
        if (!cell || cell === '休' || cell.indexOf('MQC') !== -1) continue;

        cell.split(/\r?\n/).forEach(rawLine => {
          const line = rawLine.trim();
          if (!line || line === '休' || line.indexOf('MQC') !== -1) return;
          const sp = SvcWeeklyPatternParser.parseTimeSpan(line);
          if (!sp) return;

          const timeMatch = line.match(/(\d{1,2}(?::\d{2})?)\s*[〜～\-ー−‐]\s*(\d{1,2}(?::\d{2})?)/);
          const prefix = timeMatch ? line.slice(0, timeMatch.index).replace(/[：:]\s*$/, '').trim() : '';
          const locKey = resolveLocKey(prefix || baseRow[c] || '');
          if (locKey === 'MQC') return;

          const workHours = UtilDate.expandWorkHours(sp.startHour, sp.endHour);
          const hours = workHours.length > 0 ? workHours.length : Math.max(1, sp.endHour - sp.startHour);
          const area = resolveArea(areaRow[c], locKey, line);
          const docName = String(names[c] || '').trim() || `医籍:${String(medIds[c] || '').trim()}`;

          periods[pKey].totalConfirmedHours += hours;
          periods[pKey].totalSlotCount += 1;
          periods[pKey].areaHoursMap[area] = (periods[pKey].areaHoursMap[area] || 0) + hours;
          if (docName) {
            periods[pKey].doctorHoursMap[docName] = (periods[pKey].doctorHoursMap[docName] || 0) + hours;
            periods[pKey].doctorSlotsMap[docName] = (periods[pKey].doctorSlotsMap[docName] || 0) + 1;
          }
        });
      }
    }

    Object.keys(periods).forEach(k => {
      const p = periods[k];
      const byNameList = Object.keys(p.doctorHoursMap)
        .map(d => `${d}:${p.doctorHoursMap[d]}h(${p.doctorSlotsMap[d] || 0}枠)`)
        .join(' / ');
      Logger.log('%s -> 合計:%sh / 枠数:%s / エリア:%s / バイネーム:%s',
        k, p.totalConfirmedHours, p.totalSlotCount, JSON.stringify(p.areaHoursMap), byNameList || 'なし');
    });
    return { periods };
  }

  return Object.freeze({ runPreviewConfirmHistoryByPeriod });
})();

function debug_previewConfirmHistoryByPeriod() {
  return DebugConfirmHistoryDisposable.runPreviewConfirmHistoryByPeriod();
}