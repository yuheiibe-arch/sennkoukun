/**
 * 役割: 勤務備考テキストから期間・拠点・隔週/第N週・曜日・時間帯・祝日/年末年始扱いを抽出し日付別枠へ展開する
 * 依存するファイル: 01_Util_Date.gs, 01_Util_Text.gs
 */
const SvcWeeklyPatternParser = (() => {
  const DOW_MAP = { '日': 0, '月': 1, '火': 2, '水': 3, '木': 4, '金': 5, '土': 6 };

  function toHalf(str) {
    return String(str || '')
      .normalize('NFKC')
      .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
      .replace(/[：]/g, ':')
      .replace(/[～〜－ー−‐-]/g, '-');
  }

  function parsePeriodRange(text, fallbackYear) {
    const s = toHalf(text);
    const m = s.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})\s*-\s*(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (m) {
      const startYmd = `${m[1]}-${String(Number(m[2])).padStart(2, '0')}-${String(Number(m[3])).padStart(2, '0')}`;
      const endYmd = `${m[4]}-${String(Number(m[5])).padStart(2, '0')}-${String(Number(m[6])).padStart(2, '0')}`;
      return { startYmd, endYmd };
    }
    const yr = Number(fallbackYear) || 2026;
    return { startYmd: `${yr}-04-01`, endYmd: `${yr + 1}-03-31` };
  }

  function parseNthWeeks(lineText) {
    const s = toHalf(lineText);
    const weeks = new Set();
    const nthMatches = s.match(/第\s*[1-5]/g) || [];
    nthMatches.forEach(tok => {
      const n = Number(tok.replace(/[^1-5]/g, ''));
      if (n >= 1 && n <= 5) weeks.add(n);
    });
    if (weeks.size > 0) return Array.from(weeks).sort((a, b) => a - b);
    if (/隔週/.test(s)) return [1, 3, 5];
    return [1, 2, 3, 4, 5];
  }

  function parseDowIndex(lineText) {
    const s = toHalf(lineText);
    const m = s.match(/([日月火水木金土])曜/);
    if (m && DOW_MAP[m[1]] !== undefined) return DOW_MAP[m[1]];
    const m2 = s.match(/(?:第[1-5・]+)?([日月火水木金土])(?:[:\s]|$)/);
    if (m2 && DOW_MAP[m2[1]] !== undefined) return DOW_MAP[m2[1]];
    return null;
  }

  function parseTimeSpan(lineText) {
    const s = toHalf(lineText);
    const m = s.match(/(\d{1,2})(?::(\d{2}))?\s*-\s*(\d{1,2})(?::(\d{2}))?/);
    if (!m) return null;
    const sH = Number(m[1]);
    const sM = Number(m[2] || 0);
    const eH = Number(m[3]);
    const eM = Number(m[4] || 0);
    if (isNaN(sH) || isNaN(eH)) return null;
    return {
      startMin: sH * 60 + sM,
      endMin: eH * 60 + eM,
      startHour: sH,
      endHour: eH
    };
  }

  function parseSpecialFlags(text) {
    const s = toHalf(text);
    const holidayWork = /祝日\s*[:：]\s*(?:勤務あり|あり|可|出勤)/.test(s)
      ? true
      : (/祝日\s*[:：]\s*(?:勤務なし|なし|不可|休)/.test(s) ? false : true);
    const yearEndWork = /年末年始\s*[:：]\s*(?:勤務あり|あり|可|出勤)/.test(s)
      ? true
      : (/年末年始\s*[:：]\s*(?:勤務なし|なし|不可|休)/.test(s) ? false : true);
    return { holidayWork, yearEndWork };
  }

  function expandTextToSlotsByDate(rawText, fallbackYear, holidaySet, ownSlotsByDate) {
    const text = String(rawText || '').trim();
    if (!text) return;

    const { startYmd, endYmd } = parsePeriodRange(text, fallbackYear);
    const { holidayWork, yearEndWork } = parseSpecialFlags(text);
    const dates = UtilDate.enumerateDates(startYmd, endYmd);
    if (dates.length === 0) return;

    const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    lines.forEach(line => {
      const baseMatch = line.match(/【([^】]+)】/);
      const baseName = baseMatch ? UtilText.cleanText(baseMatch[1]) : '';
      const dowIdx = parseDowIndex(line);
      const timeSpan = parseTimeSpan(line);
      if (dowIdx === null || !timeSpan) return;

      const nthList = parseNthWeeks(line);
      const nthSet = new Set(nthList);

      dates.forEach(ymd => {
        const meta = UtilDate.getDayMeta(ymd);
        if (!meta) return;
        if (meta.dow !== dowIdx) return;
        if (!nthSet.has(meta.nthWeek)) return;

        const isHol = Boolean(holidaySet && holidaySet.has(ymd));
        if (isHol && !holidayWork) return;
        if (meta.isYearEnd && !yearEndWork) return;

        if (!ownSlotsByDate[ymd]) ownSlotsByDate[ymd] = [];
        ownSlotsByDate[ymd].push({
          baseName,
          startMin: timeSpan.startMin,
          endMin: timeSpan.endMin,
          startHour: timeSpan.startHour,
          endHour: timeSpan.endHour,
          source: 'weekly_pattern'
        });
      });
    });
  }

  return Object.freeze({
    parsePeriodRange,
    parseNthWeeks,
    parseDowIndex,
    parseTimeSpan,
    parseSpecialFlags,
    expandTextToSlotsByDate
  });
})();