/**
 * 役割: 常勤・定期非常勤の「勤務備考」を解析し、期間ブロック・曜日・第N週・丸め時刻・祝日/年末年始設定に構造化する
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs
 */
const NoteParser = (() => {
  const DOW_MAP = { '日': 0, '月': 1, '火': 2, '水': 3, '木': 4, '金': 5, '土': 6 };

  /**
   * 時刻丸めルール（要件4.4: 1時間まるごと勤務していない時間帯は募集枠にする）
   * ・開始時刻は切り上げる（09:30 → 10）
   * ・終了時刻は切り捨てる（17:30 → 17, 20:15 → 20）
   */
  function roundStartHour(hh, mm) {
    return Number(mm) > 0 ? Number(hh) + 1 : Number(hh);
  }

  function roundEndHour(hh, mm) {
    return Number(hh); // 分が何分であっても切り捨て
  }

  /** 週・曜日指定文字列（例: "毎週火曜日", "第1・3・5水曜日", "隔週土曜日"）を解析する */
  function parseFreqAndDows(specStr) {
    const s = UtilText.cleanText(specStr);
    let weeks = [1, 2, 3, 4, 5];
    let isBiweeklyUnspecified = false;

    const nthMatch = s.match(/第([1-5・,、\s]+)([^\d])/);
    if (nthMatch) {
      const nums = nthMatch[1].match(/[1-5]/g);
      if (nums && nums.length > 0) weeks = nums.map(Number);
    } else if (s.includes('隔週')) {
      // 週番号の指定がない「隔週」は全週を埋まっている扱いにする（要件4.3）
      weeks = [1, 2, 3, 4, 5];
      isBiweeklyUnspecified = true;
    } else if (!s.includes('毎週')) {
      // 「毎週」「第N」「隔週」のいずれも無い場合は解析不能
      return null;
    }

    const dowPart = s.replace(/第[1-5・,、\s]+/g, '').replace(/毎週|隔週|曜日|曜/g, '');
    const dows = [];
    for (const ch of dowPart) {
      if (DOW_MAP[ch] !== undefined && !dows.includes(DOW_MAP[ch])) {
        dows.push(DOW_MAP[ch]);
      }
    }
    if (dows.length === 0) return null;

    return { weeks, dows, isBiweeklyUnspecified };
  }

  /**
   * 医師1名分の勤務備考テキストを解析し、{ blocks, errors } を返す
   */
  function parseDoctorRecord(rec, resolveBaseKeyFn) {
    const errors = [];
    const rawNote = UtilText.cleanText(rec.note);
    if (!rawNote) return { blocks: [], errors };

    const lines = rawNote.split(/\r?\n/).map(l => UtilText.cleanText(l)).filter(Boolean);
    const periodRe = /^(\d{4}[\/\-年]\d{1,2}[\/\-月]\d{1,2}日?)\s*[～~〜\-－]\s*(\d{4}[\/\-年]\d{1,2}[\/\-月]\d{1,2}日?)(.*)$/;
    const shiftRe = /^【([^】]+)】\s*(.+?)[:：]\s*(\d{1,2}):(\d{2})\s*[～~〜\-－]\s*(\d{1,2}):(\d{2})/;

    const rawBlocks = [];
    let current = null;

    lines.forEach(line => {
      const pm = line.match(periodRe);
      if (pm) {
        if (current) rawBlocks.push(current);
        current = {
          startYmd: UtilDate.toYmd(pm[1]),
          endYmd: UtilDate.toYmd(pm[2]),
          lines: []
        };
        const rest = UtilText.cleanText(pm[3]);
        if (rest) current.lines.push(rest);
        return;
      }
      if (!current) {
        // 期間指定行が無いままシフト行が始まった場合は通年ブロックとして救済しエラー記録
        current = { startYmd: '2000-01-01', endYmd: '2099-12-31', lines: [], missingPeriod: true };
      }
      current.lines.push(line);
    });
    if (current) rawBlocks.push(current);

    const blocks = [];

    rawBlocks.forEach((b, bIdx) => {
      const targetLabel = `${rec.name}（${rec.rowNumber}行目・ブロック${bIdx + 1}）`;
      if (b.missingPeriod || !b.startYmd || !b.endYmd) {
        errors.push({
          category: '期間記載不備', sourceSheet: rec.sourceSheet, target: targetLabel,
          message: '期間指定（YYYY/MM/DD～YYYY/MM/DD）が見つかりません', snippet: b.lines.join(' / ').slice(0, 120)
        });
      }

      let holidayWork = null;
      let yearEndWork = null;
      const shifts = [];

      b.lines.forEach(line => {
        // 同一行または末尾行の（祝日：勤務あり／年末年始：勤務なし）を検出
        const holMatch = line.match(/祝日[:：]\s*勤務(あり|なし)/);
        const yeMatch = line.match(/年末年始[:：]\s*勤務(あり|なし)/);
        if (holMatch) holidayWork = (holMatch[1] === 'あり');
        if (yeMatch) yearEndWork = (yeMatch[1] === 'あり');

        // 祝日設定だけの行はシフト解析をスキップ
        if (/^[（(].*祝日.*[）)]$/.test(line)) return;

        const sm = line.match(shiftRe);
        if (!sm) {
          errors.push({
            category: 'シフト行解析不能', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: 'シフト書式（【拠点】曜日：開始～終了）として解釈できません', snippet: line
          });
          return;
        }

        const rawBaseName = sm[1];
        const freqSpec = sm[2];
        const baseKey = resolveBaseKeyFn(rawBaseName, rec.dept);
        if (!baseKey) {
          errors.push({
            category: '拠点名未登録', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: `拠点マスタの表記揺れに「【${rawBaseName}】(${rec.dept})」が見つかりません`, snippet: line
          });
          return;
        }

        const parsedFreq = parseFreqAndDows(freqSpec);
        if (!parsedFreq) {
          errors.push({
            category: '週・曜日解析不能', sourceSheet: rec.sourceSheet, target: targetLabel,
            message: `頻度・曜日の指定「${freqSpec}」を解釈できません`, snippet: line
          });
          return;
        }

        const startH = roundStartHour(sm[3], sm[4]);
        const endH = roundEndHour(sm[5], sm[6]);
        if (endH > startH) {
          shifts.push({
            baseKey,
            weeks: parsedFreq.weeks,
            dows: parsedFreq.dows,
            startHour: startH,
            endHour: endH
          });
        }
      });

      // 祝日・年末年始の記載漏れは「勤務あり（埋まっている）」扱いにし解析エラー一覧へ出す（要件4.3）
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

    return { blocks, errors };
  }

  return Object.freeze({
    roundStartHour,
    roundEndHour,
    parseDoctorRecord
  });
})();