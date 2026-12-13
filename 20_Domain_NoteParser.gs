/**
 * 役割: 常勤・定期非常勤の「勤務備考」を解析し、期間ブロック・曜日・第N週・隔週・丸め時刻・祝日/年末年始設定に構造化する
 *       （医師情報ブック「共通ヘルパー関数.gs」の最強パーサー仕様と完全互換）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs
 */
const NoteParser = (() => {
  const DOW_MAP = { '日': 0, '月': 1, '火': 2, '水': 3, '木': 4, '金': 5, '土': 6 };
  const RANGE_CHARS = '[～~〜\\-－−ーｰ\\u2010-\\u2015\\u2212]';

  function roundStartHour(hh, mm) {
    return Number(mm) > 0 ? Number(hh) + 1 : Number(hh);
  }

  function roundEndHour(hh, mm) {
    return Number(hh);
  }

  /** 拠点名の長音（センター北・ららぽーと等）を壊さず、全角数字と日付・時刻間の波線・ハイフンのみ正規化する */
  function standardizeLine(rawLine) {
    if (!rawLine) return '';
    let s = String(rawLine).normalize('NFKC').trim();
    s = s.replace(/^["']|["']$/g, '').trim();

    const dateToken = '\\d{4}\\s*[\\/\\.\\-年]\\s*\\d{1,2}\\s*[\\/\\.\\-月]\\s*\\d{1,2}\\s*日?';
    const shortDateToken = '\\d{1,2}\\s*[\\/月]\\s*\\d{1,2}\\s*日?';
    const timeToken = '\\d{1,2}(?::\\d{2})?\\s*時?';

    s = s.replace(new RegExp(`(${dateToken})\\s*${RANGE_CHARS}+\\s*(${dateToken})?`, 'g'), (_, d1, d2) => d2 ? `${d1}～${d2}` : `${d1}～`);
    s = s.replace(new RegExp(`(${timeToken})\\s*${RANGE_CHARS}+\\s*(${timeToken})`, 'g'), '$1～$2');
    s = s.replace(new RegExp(`(${shortDateToken})\\s*${RANGE_CHARS}+`, 'g'), '$1～');
    return s;
  }

  function parseRuleFlag(val) {
    if (val === null || val === undefined) return null;
    const s = String(val).normalize('NFKC').trim();
    if (!s || s === 'ー' || s === '-') return null;
    if (/(なし|無|休|×|不可)/.test(s)) return false;
    if (/(あり|有|勤|○|◯|可)/.test(s)) return true;
    return null;
  }

  function parsePeriodHeaderLine(stdLine) {
    if (/[【】]/.test(stdLine) && /(月|火|水|木|金|土|日)曜?/.test(stdLine)) return null;

    const re = /^[■●▼※・\s]*(\d{4}\s*[\/\.\-年]\s*\d{1,2}\s*[\/\.\-月]\s*\d{1,2}\s*日?)\s*(?:～\s*(\d{4}\s*[\/\.\-年]\s*\d{1,2}\s*[\/\.\-月]\s*\d{1,2}\s*日?)?)?(.*)$/;
    const m = stdLine.match(re);
    if (!m) return null;

    const rest = String(m[3] || '').trim();
    if (/\d{1,2}:\d{2}/.test(rest)) return null;

    const startYmd = UtilDate.toYmd(m[1]);
    if (!startYmd) return null;
    const endYmd = m[2] ? UtilDate.toYmd(m[2]) : '';

    return {
      startYmd,
      endYmd,
      openEnded: !endYmd,
      rest
    };
  }

  function extractTimeFromLine(lineNoBreak) {
    const colonRe = /(\d{1,2}):(\d{2})\s*～\s*(\d{1,2})(?::(\d{2}))?/;
    let m = lineNoBreak.match(colonRe);
    if (m) {
      return {
        matchedText: m[0],
        startH: roundStartHour(m[1], m[2]),
        endH: roundEndHour(m[3], m[4] || 0)
      };
    }

    const hourOnlyRe = /(?:[:：\s]|曜(?:日)?)(\d{1,2})\s*時?\s*～\s*(\d{1,2})\s*時?/;
    m = lineNoBreak.match(hourOnlyRe);
    if (m) {
      const timePart = m[0].replace(/^[:：\s]|^曜(?:日)?/, '');
      return {
        matchedText: timePart,
        startH: roundStartHour(m[1], 0),
        endH: roundEndHour(m[2], 0)
      };
    }
    return null;
  }

  /**
   * 拠点と時刻を除いた文字列から「第N週／隔週／奇数・偶数週／アンカー日」と「曜日」を抽出する
   * （医師情報「共通ヘルパー関数.gs」の数字全抽出ロジック＋隔週拡張）
   */
  function parseFreqAndDowsRobust(freqSpec, blockStartYmd) {
    let s = String(freqSpec || '').normalize('NFKC').trim();
    if (!s) return null;

    let biweeklyAnchorYmd = null;
    const anchorMatch = s.match(/(?:(\d{4})\s*[\/\-年]\s*)?(?<!第)(\d{1,2})\s*[\/月]\s*(\d{1,2})\s*日?(?!\s*週)/);
    if (anchorMatch) {
      const yr = anchorMatch[1] || (blockStartYmd ? blockStartYmd.slice(0, 4) : String(new Date().getFullYear()));
      const mo = Number(anchorMatch[2]);
      const dy = Number(anchorMatch[3]);
      if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31) {
        const candidate = UtilDate.toYmd(`${yr}/${mo}/${dy}`);
        if (candidate) biweeklyAnchorYmd = candidate;
        s = s.replace(anchorMatch[0], ' ');
      }
    }

    const cleanedForDow = s
      .replace(/祝日|休日|平日|年末年始|終日/g, ' ')
      .replace(/曜日|曜/g, ' ');

    const dows = [];
    for (const ch of cleanedForDow) {
      if (DOW_MAP[ch] !== undefined && !dows.includes(DOW_MAP[ch])) {
        dows.push(DOW_MAP[ch]);
      }
    }
    if (dows.length === 0) return null;

    let weeks = [1, 2, 3, 4, 5];
    let isBiweeklyUnspecified = false;

    const weekDigits = s.match(/[1-5]/g);
    if (s.includes('毎週')) {
      weeks = [1, 2, 3, 4, 5];
    } else if (weekDigits && weekDigits.length > 0) {
      weeks = Array.from(new Set(weekDigits.map(Number))).filter(n => n >= 1 && n <= 5).sort((a, b) => a - b);
    } else if (s.includes('奇数週')) {
      weeks = [1, 3, 5];
    } else if (s.includes('偶数週')) {
      weeks = [2, 4];
    } else if (s.includes('隔週')) {
      weeks = [1, 2, 3, 4, 5];
      if (!biweeklyAnchorYmd) {
        isBiweeklyUnspecified = true;
      }
    } else {
      // 「毎週」「第N」「隔週」の記載が省略された曜日指定（例：【拠点】火曜日：9:00～18:00）も毎週として扱う
      weeks = [1, 2, 3, 4, 5];
    }

    return { weeks, dows, isBiweeklyUnspecified, biweeklyAnchorYmd };
  }

  function minusOneDayYmd(ymd) {
    const dt = UtilDate.parseYmd(ymd);
    if (!dt) return '2099-12-31';
    dt.setDate(dt.getDate() - 1);
    return UtilDate.toYmd(dt) || '2099-12-31';
  }

  /** 医師1名分の勤務備考テキストを解析し、{ blocks, errors, hasIrregular } を返す */
  function parseDoctorRecord(rec, resolveBaseKeyFn) {
    const errors = [];
    let hasIrregular = false;
    const rawNote = UtilText.cleanText(rec.note);
    if (!rawNote) return { blocks: [], errors, hasIrregular: false };

    const sheetHolFlag = parseRuleFlag(rec.holidayRule);
    const sheetYeFlag = parseRuleFlag(rec.yearEndRule);

    const lines = rawNote.split(/\r?\n/).map(standardizeLine).filter(Boolean);
    const rawBlocks = [];
    let current = null;

    lines.forEach(line => {
      const ph = parsePeriodHeaderLine(line);
      if (ph) {
        if (current) rawBlocks.push(current);
        current = {
          startYmd: ph.startYmd,
          endYmd: ph.endYmd,
          openEnded: ph.openEnded,
          lines: []
        };
        if (ph.rest) current.lines.push(ph.rest);
        return;
      }
      if (!current) {
        current = { startYmd: '2000-01-01', endYmd: '2099-12-31', openEnded: true, lines: [], missingPeriod: true };
      }
      current.lines.push(line);
    });
    if (current) rawBlocks.push(current);

    for (let i = 0; i < rawBlocks.length; i++) {
      if (rawBlocks[i].openEnded || !rawBlocks[i].endYmd) {
        rawBlocks[i].endYmd = (i + 1 < rawBlocks.length && rawBlocks[i + 1].startYmd)
          ? minusOneDayYmd(rawBlocks[i + 1].startYmd)
          : '2099-12-31';
      }
    }

    const blocks = [];

    rawBlocks.forEach((b, bIdx) => {
      const targetLabel = `${rec.name}（${rec.rowNumber}行目・ブロック${bIdx + 1}）`;
      if (b.missingPeriod || !b.startYmd) {
        errors.push({
          category: '期間記載不備', sourceSheet: rec.sourceSheet, target: targetLabel,
          message: '期間指定（YYYY/MM/DD～YYYY/MM/DD）が見つかりません', snippet: b.lines.join(' / ').slice(0, 120)
        });
      }

      let holidayWork = null;
      let yearEndWork = null;
      const shifts = [];

      b.lines.forEach(line => {
        const holMatch = line.match(/祝日\s*[:：]\s*([^\s／/）)]+)/);
        const yeMatch = line.match(/年末年始\s*[:：]\s*([^\s／/）)]+)/);
        if (holMatch) {
          const f = parseRuleFlag(holMatch[1]);
          if (f !== null) holidayWork = f;
        }
        if (yeMatch) {
          const f = parseRuleFlag(yeMatch[1]);
          if (f !== null) yearEndWork = f;
        }

        if (/^[（(].*(?:祝日|年末年始).*[）)]$/.test(line)) return;
        if (/^(?:休日|勤務なし|休み|ー|-)$/.test(line)) return;

        if (line.includes('変則')) {
          hasIrregular = true;
          return;
        }

        const lineNoBreak = line.replace(/[（(]\s*休憩[^）)]*[）)]/g, ' ').trim();
        const timeInfo = extractTimeFromLine(lineNoBreak);
        if (!timeInfo) {
          errors.push({
            category: 'シフト行解析不能', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: 'シフト時刻（開始～終了）を解釈できません', snippet: line
          });
          return;
        }

        const bracketMatches = Array.from(lineNoBreak.matchAll(/【([^】]+)】/g)).map(m => m[1]);
        const rawBaseName = bracketMatches.length > 0
          ? bracketMatches[bracketMatches.length - 1]
          : (rec.mainDuty || '');

        const freqSpec = lineNoBreak
          .replace(/【[^】]+】/g, ' ')
          .replace(timeInfo.matchedText, ' ')
          .replace(/[:：]/g, ' ')
          .trim();

        const parsedFreq = parseFreqAndDowsRobust(freqSpec, b.startYmd);
        if (!parsedFreq) {
          errors.push({
            category: '週・曜日解析不能', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: `頻度・曜日の指定「${freqSpec}」を解釈できません`, snippet: line
          });
          return;
        }

        if (parsedFreq.isBiweeklyUnspecified) {
          hasIrregular = true;
        }

        const startH = timeInfo.startH;
        const endH = timeInfo.endH;
        if (endH <= startH) return;

        // 午前/午後で拠点が異なる併記（例：【拠点A/拠点B】9:00～18:00）にも対応
        const slashParts = String(rawBaseName || '').split(/[\/／]/).map(s => UtilText.cleanText(s)).filter(Boolean);
        if (slashParts.length === 2 && startH < 13 && endH > 15) {
          const keyAm = resolveBaseKeyFn(slashParts[0], rec.dept);
          const keyPm = resolveBaseKeyFn(slashParts[1], rec.dept);
          if (keyAm) {
            shifts.push({
              baseKey: keyAm,
              weeks: parsedFreq.weeks,
              dows: parsedFreq.dows,
              startHour: startH,
              endHour: 13,
              isBiweeklyUnspecified: parsedFreq.isBiweeklyUnspecified,
              biweeklyAnchorYmd: parsedFreq.biweeklyAnchorYmd
            });
          }
          if (keyPm) {
            shifts.push({
              baseKey: keyPm,
              weeks: parsedFreq.weeks,
              dows: parsedFreq.dows,
              startHour: 15,
              endHour: endH,
              isBiweeklyUnspecified: parsedFreq.isBiweeklyUnspecified,
              biweeklyAnchorYmd: parsedFreq.biweeklyAnchorYmd
            });
          }
          if (!keyAm && !keyPm) {
            errors.push({
              category: '拠点名未登録', sourceSheet: rec.sourceSheet, target: targetLabel,
              message: `拠点マスタに「【${rawBaseName}】(${rec.dept})」が見つかりません`, snippet: line
            });
          }
          return;
        }

        const baseKey = resolveBaseKeyFn(rawBaseName, rec.dept);
        if (!baseKey) {
          errors.push({
            category: '拠点名未登録', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: `拠点マスタの表記揺れに「【${rawBaseName}】(${rec.dept})」が見つかりません`, snippet: line
          });
          return;
        }

        shifts.push({
          baseKey,
          weeks: parsedFreq.weeks,
          dows: parsedFreq.dows,
          startHour: startH,
          endHour: endH,
          isBiweeklyUnspecified: parsedFreq.isBiweeklyUnspecified,
          biweeklyAnchorYmd: parsedFreq.biweeklyAnchorYmd
        });
      });

      if (holidayWork === null && sheetHolFlag !== null) holidayWork = sheetHolFlag;
      if (yearEndWork === null && sheetYeFlag !== null) yearEndWork = sheetYeFlag;

      if (shifts.length > 0 && (holidayWork === null || yearEndWork === null)) {
        errors.push({
          category: '祝日・年末年始記載漏れ', sourceSheet: rec.sourceSheet, target: targetLabel,
          message: '祝日／年末年始の勤務記載がないため「勤務あり（埋まり）」として処理しました',
          snippet: b.lines.join(' / ').slice(0, 120)
        });
      }

      blocks.push({
        startYmd: b.startYmd || '2000-01-01',
        endYmd: b.endYmd || '2099-12-31',
        joinDate: rec.joinDate || '',
        leaveDate: rec.leaveDate || '',
        holidayWork: holidayWork === null ? true : holidayWork,
        yearEndWork: yearEndWork === null ? true : yearEndWork,
        shifts
      });
    });

    return { blocks, errors, hasIrregular };
  }

  return Object.freeze({
    roundStartHour,
    roundEndHour,
    parseDoctorRecord
  });
})();