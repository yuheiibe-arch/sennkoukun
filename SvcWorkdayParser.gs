/**
 * 役割: 勤務備考テキストの正規化・ブロック解析・勤務時間帯展開
 */
const SvcWorkdayParser = (() => {
  const DOW_TO_NUM = { '日': 0, '月': 1, '火': 2, '水': 3, '木': 4, '金': 5, '土': 6 };

  function toHalfWidth(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/[０-９]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0));
  }

  function stripTime(dt) {
    if (!(dt instanceof Date) || isNaN(dt.getTime())) return null;
    return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  }

  function formatYmd(dt) {
    const d = stripTime(dt);
    if (!d) return '';
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function parseFlexibleDate(val, fallbackYear) {
    if (!val) return null;
    if (val instanceof Date && !isNaN(val.getTime())) return stripTime(val);
    const s = toHalfWidth(val).trim();
    if (!s) return null;
    const mFull = s.match(/(\d{4})\s*[\/\.\-年]\s*(\d{1,2})\s*[\/\.\-月]\s*(\d{1,2})/);
    if (mFull) return new Date(Number(mFull[1]), Number(mFull[2]) - 1, Number(mFull[3]));
    const mMd = s.match(/^(\d{1,2})\s*[\/\.\-月]\s*(\d{1,2})/);
    if (mMd && fallbackYear) {
      const mo = Number(mMd[1]);
      const da = Number(mMd[2]);
      const yr = mo <= 3 ? Number(fallbackYear) + 1 : Number(fallbackYear);
      return new Date(yr, mo - 1, da);
    }
    return null;
  }

  function isYearEndHoliday(dt) {
    const m = dt.getMonth() + 1;
    const d = dt.getDate();
    return (m === 12 && d >= 29) || (m === 1 && d <= 3);
  }

  function normalizeTimeLine(line) {
    return toHalfWidth(line)
      .replace(/(\d{1,2}[:：]\d{2})\s*[-~～〜ｰ\u2010\u2011\u2013\u2014\u2212]+\s*(\d{1,2}[:：]\d{2})/g, '$1～$2')
      .replace(/(曜日)\s*(\d{1,2}[:：])/g, '$1：$2');
  }

  function parseTimeRangeMinutes(line) {
    const s = normalizeTimeLine(line);
    const m = s.match(/(\d{1,2})[:：](\d{2})\s*[～~〜\-ｰ\u2010\u2011\u2013\u2014\u2212]\s*(\d{1,2})[:：](\d{2})/);
    if (!m) return null;
    const startMin = Number(m[1]) * 60 + Number(m[2]);
    let endMin = Number(m[3]) * 60 + Number(m[4]);
    if (endMin <= startMin) endMin += 24 * 60;
    return { startMin, endMin };
  }

  function parseRemarksToBlocks(rawText, yearStr) {
    const text = normalizeTimeLine(rawText).replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (!text) return [];

    const fyStart = new Date(Number(yearStr), 3, 1);
    const fyEnd = new Date(Number(yearStr) + 1, 2, 31);
    const lines = text.split('\n');
    const blocks = [];

    let current = {
      startDate: fyStart,
      endDate: fyEnd,
      noHoliday: false,
      noNewYear: false,
      hasExplicitFooter: false,
      rules: []
    };
    let sawPeriod = false;
    let globalNoHoliday = null;
    let globalNoNewYear = null;

    lines.forEach(rawLine => {
      const line = rawLine.trim();
      if (!line) return;

      const pMatch = line.match(/(\d{4}[\/\.\-]\d{1,2}[\/\.\-]\d{1,2})\s*[～~〜\-]\s*(\d{4}[\/\.\-]\d{1,2}[\/\.\-]\d{1,2})/);
      if (pMatch) {
        if (sawPeriod || current.rules.length > 0) blocks.push(current);
        current = {
          startDate: parseFlexibleDate(pMatch[1], yearStr) || fyStart,
          endDate: parseFlexibleDate(pMatch[2], yearStr) || fyEnd,
          noHoliday: false,
          noNewYear: false,
          hasExplicitFooter: false,
          rules: []
        };
        sawPeriod = true;
        return;
      }

      if (/祝日|年末年始/.test(line)) {
        const holMatch = line.match(/祝日[：:]\s*([^\s／/）)]+)/);
        const nyMatch = line.match(/年末年始[：:]\s*([^\s／/）)]+)/);
        const hVal = holMatch ? /(無|なし|×|不可|勤務なし)/.test(holMatch[1]) : null;
        const nVal = nyMatch ? /(無|なし|×|不可|勤務なし)/.test(nyMatch[1]) : null;
        if (hVal !== null) {
          current.noHoliday = hVal;
          globalNoHoliday = hVal;
          current.hasExplicitFooter = true;
        }
        if (nVal !== null) {
          current.noNewYear = nVal;
          globalNoNewYear = nVal;
          current.hasExplicitFooter = true;
        }
        return;
      }

      if (/シフトなし|シフト表による/.test(line)) return;

      const lineNoLoc = line.replace(/【[^】]*】/g, '');
      const dowMatch = lineNoLoc.match(/(月|火|水|木|金|土|日)曜?日?/);
      const tr = parseTimeRangeMinutes(lineNoLoc);
      if (!dowMatch || !tr) return;

      const targetDow = DOW_TO_NUM[dowMatch[1]];
      const prefix = lineNoLoc.split(dowMatch[0])[0];

      let mode = 'weekly';
      let weekNums = [];
      if (/隔週/.test(prefix)) {
        mode = 'biweekly';
      } else if (/毎週/.test(prefix) || prefix.trim() === '') {
        mode = 'weekly';
      } else {
        const digits = (prefix.match(/[1-5]/g) || []).map(Number).filter(n => n >= 1 && n <= 5);
        if (digits.length > 0) {
          mode = 'nth';
          weekNums = Array.from(new Set(digits));
        }
      }

      current.rules.push({
        dow: targetDow,
        mode,
        weekNums,
        startMin: tr.startMin,
        endMin: tr.endMin
      });
    });

    if (sawPeriod || current.rules.length > 0) blocks.push(current);

    blocks.forEach(blk => {
      if (!blk.hasExplicitFooter) {
        if (globalNoHoliday !== null) blk.noHoliday = globalNoHoliday;
        if (globalNoNewYear !== null) blk.noNewYear = globalNoNewYear;
      }
    });

    return blocks;
  }

  function expandSlotsByDate(blocks, holidaySet, targetSlotMap) {
    function pushSlot(ymd, startMin, endMin) {
      if (!targetSlotMap[ymd]) targetSlotMap[ymd] = [];
      targetSlotMap[ymd].push({ startMin, endMin });
    }

    blocks.forEach(blk => {
      if (!blk.startDate || !blk.endDate || blk.startDate > blk.endDate) return;
      blk.rules.forEach(rule => {
        let firstDt = null;
        const cur = new Date(blk.startDate.getFullYear(), blk.startDate.getMonth(), blk.startDate.getDate());
        while (cur <= blk.endDate) {
          if (cur.getDay() === rule.dow) {
            if (!firstDt) firstDt = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate());
            const ymd = formatYmd(cur);
            const isHol = holidaySet.has(ymd) || cur.getDay() === 0;
            const isYe = isYearEndHoliday(cur);

            let hit = false;
            if (rule.mode === 'weekly') hit = true;
            else if (rule.mode === 'nth') hit = rule.weekNums.includes(Math.floor((cur.getDate() - 1) / 7) + 1);
            else if (rule.mode === 'biweekly') hit = (Math.round((cur.getTime() - firstDt.getTime()) / 86400000) % 14 === 0);

            if (hit && !(blk.noHoliday && isHol) && !(blk.noNewYear && isYe)) {
              pushSlot(ymd, rule.startMin, rule.endMin);
            }
          }
          cur.setDate(cur.getDate() + 1);
        }
      });
    });
  }

  return {
    toHalfWidth,
    stripTime,
    formatYmd,
    parseFlexibleDate,
    parseTimeRangeMinutes,
    parseRemarksToBlocks,
    expandSlotsByDate
  };
})();