/**
 * 2027年度 移行シート（常勤・定期非常勤）から関西全10拠点のシフトを読み取り、
 * 1. パース不備（見出し消え・時刻コロン抜け等）の警告
 * 2. 拠点別の充足シフト一覧
 * 3. 毎週の空き枠・第N週の空き枠（09:00-13:00 / 15:00-21:00 ベース）
 * を一括でログ出力する
 */
function debug_previewKansai2027All10Bases() {
  const MIGRATION_SS_ID = '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k';

  // 関西10拠点の正規化マップ
  const KANSAI_BASES = [
    { canon: 'あべの', patterns: ['あべの'] },
    { canon: '阿波座', patterns: ['阿波座'] },
    { canon: '今里', patterns: ['今里'] },
    { canon: '堺鉄砲町', patterns: ['堺鉄砲町', '鉄砲町'] },
    { canon: '千里丘', patterns: ['千里丘'] },
    { canon: '長吉長原', patterns: ['長吉長原', '長原'] },
    { canon: '鶴見緑地', patterns: ['鶴見緑地', '鶴見'] },
    { canon: '天美', patterns: ['セブンパーク天美', '天美'] },
    { canon: '東岸和田', patterns: ['東岸和田', '岸和田'] },
    { canon: '豊中', patterns: ['豊中駅前', '豊中'] }
  ];

  const DAYS = ['月', '火', '水', '木', '金', '土', '日'];
  // 営業時間スロット（30分刻み: 09:00-13:00, 15:00-21:00 ※13:00-15:00は昼休診）
  const OPEN_INTERVALS = [
    [9 * 60, 13 * 60],
    [15 * 60, 21 * 60]
  ];

  function resolveKansaiBase(raw) {
    const s = String(raw || '').normalize('NFKC').trim();
    if (!s) return null;
    for (const b of KANSAI_BASES) {
      if (b.patterns.some(p => s.includes(p))) return b.canon;
    }
    return null;
  }

  function parseTimeMin(tStr) {
    const s = String(tStr || '').normalize('NFKC').trim();
    let m = s.match(/^(\d{1,2})[:：](\d{2})$/);
    if (m) return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
    // コロン抜け（例: 1800, 900）も救済しつつ警告対象にする
    m = s.match(/^(\d{3,4})$/);
    if (m) {
      const num = m[1].padStart(4, '0');
      return parseInt(num.slice(0, 2), 10) * 60 + parseInt(num.slice(2, 4), 10);
    }
    return null;
  }

  function fmtMin(min) {
    const h = String(Math.floor(min / 60)).padStart(2, '0');
    const m = String(min % 60).padStart(2, '0');
    return `${h}:${m}`;
  }

  // schedule[base][day][week(1..5)] = Array of { start, end, doc, type, hol }
  const schedule = {};
  KANSAI_BASES.forEach(b => {
    schedule[b.canon] = {};
    DAYS.forEach(d => {
      schedule[b.canon][d] = { 1: [], 2: [], 3: [], 4: [], 5: [] };
    });
  });

  const warnings = [];
  const migSs = SpreadsheetApp.openById(MIGRATION_SS_ID);

  [
    { shName: '(調整)常勤2027年度', typeLabel: '常' },
    { shName: '(調整)定期非常勤2027年度', typeLabel: '定' }
  ].forEach(({ shName, typeLabel }) => {
    const sh = migSs.getSheetByName(shName);
    if (!sh) {
      warnings.push(`[シート欠落] ${shName} が見つかりません`);
      return;
    }
    const vals = sh.getDataRange().getDisplayValues();
    if (!vals.length) return;
    const headers = vals[0].map(h => String(h || '').normalize('NFKC').trim());

    const nameIdx = headers.findIndex(h => h === '医師名');
    const mainBaseIdx = headers.findIndex(h => h === '主務');
    const holIdx = headers.findIndex(h => h === '祝日');
    let remarkIdx = headers.findIndex(h => h === '勤務備考');

    // ヘッダー文字が消えている場合のフォールバック（勤務備考（休憩あり）の左隣、または13列目付近）
    if (remarkIdx < 0) {
      const restIdx = headers.findIndex(h => h.includes('勤務備考') && h.includes('休憩'));
      if (restIdx > 0) {
        remarkIdx = restIdx - 1;
        warnings.push(`[見出し欠落] ${shName} の列${remarkIdx + 1}（1行目）に「勤務備考」の見出しがありません（自動補正で読取済）`);
      }
    }

    for (let r = 1; r < vals.length; r++) {
      const row = vals[r];
      const docName = nameIdx >= 0 ? String(row[nameIdx] || '').trim() : '';
      const mainBase = mainBaseIdx >= 0 ? String(row[mainBaseIdx] || '').trim() : '';
      const holCol = holIdx >= 0 ? String(row[holIdx] || '').trim() : '';
      const remark = remarkIdx >= 0 ? String(row[remarkIdx] || '').trim() : '';
      if (!docName && !remark) continue;
      if (!remark) continue;

      const normRemark = remark.normalize('NFKC');
      let holFlag = holCol;
      if (/祝日\s*[:：]\s*(勤務あり|あり|有)/.test(normRemark)) holFlag = '祝有';
      else if (/祝日\s*[:：]\s*(勤務なし|なし|無)/.test(normRemark)) holFlag = '祝無';
      else holFlag = holCol === '有' ? '祝有' : (holCol === '無' ? '祝無' : '祝?');

      let activeBaseRaw = mainBase;
      normRemark.split(/\r?\n/).forEach(rawLine => {
        const line = rawLine.trim();
        if (!line || /^202\d\//.test(line) || line.includes('祝日:') || line.includes('年末年始')) return;

        const bMatch = line.match(/【([^】]+)】/);
        if (bMatch) activeBaseRaw = bMatch[1].trim();
        const canonBase = resolveKansaiBase(activeBaseRaw);
        if (!canonBase) return;

        // 週指定＆曜日＆時間の抽出
        const body = line.replace(/【[^】]+】/, '').replace(/\(休憩[^)]*\)/g, '').trim();
        if (!/[月火水木金土日]曜/.test(body) && !/\d/.test(body)) return;

        // コロン抜けチェック
        if (/(?:^|[^\d:])\d{3,4}\s*[~〜\-ー]/.test(body) || /[~〜\-ー]\s*\d{3,4}(?:$|[^\d:])/.test(body)) {
          warnings.push(`[時刻コロン抜け] ${shName} R${r + 1} ${docName}: "${rawLine.trim()}"`);
        }

        const dayMatch = body.match(/([月火水木金土日])曜日?/);
        const timeMatch = body.match(/(\d{1,2}[:：]\d{2}|\d{3,4})\s*[~〜\-ー]\s*(\d{1,2}[:：]\d{2}|\d{3,4})/);
        if (!dayMatch || !timeMatch) {
          warnings.push(`[パース不可行] ${shName} R${r + 1} ${docName}: "${rawLine.trim()}"`);
          return;
        }

        const day = dayMatch[1];
        const startMin = parseTimeMin(timeMatch[1]);
        const endMin = parseTimeMin(timeMatch[2]);
        if (startMin === null || endMin === null || startMin >= endMin) {
          warnings.push(`[時刻不正] ${shName} R${r + 1} ${docName}: "${rawLine.trim()}"`);
          return;
        }

        let weeks = [1, 2, 3, 4, 5];
        const wkPart = body.split(/[月火水木金土日]曜/)[0];
        if (wkPart.includes('第')) {
          const nums = (wkPart.match(/[1-5]/g) || []).map(Number);
          if (nums.length > 0) weeks = [...new Set(nums)];
        } else if (wkPart.includes('隔週')) {
          warnings.push(`[隔週表記（第N週未指定）] ${shName} R${r + 1} ${docName}: "${rawLine.trim()}"`);
        }

        weeks.forEach(w => {
          schedule[canonBase][day][w].push({
            start: startMin,
            end: endMin,
            doc: docName,
            type: typeLabel,
            hol: holFlag,
            rawWeeks: weeks.length === 5 ? '毎週' : `第${weeks.join('・')}`
          });
        });
      });
    }
  });

  Logger.log('=== 1. シート書式・パース警告 (%s件) ===', warnings.length);
  warnings.forEach(w => Logger.log('  ⚠ %s', w));

  Logger.log('\n=== 2. 関西全10拠点 プレリリース用 空き枠＆配置サマリ ===');
  KANSAI_BASES.forEach(({ canon }) => {
    Logger.log('■%s', canon);
    const weeklyVacancies = [];
    const partialVacancies = [];

    DAYS.forEach(day => {
      // 30分単位で各週(1..5)の空きを判定
      const slotEmptyWeeks = new Map(); // "start-end" -> weeks[]
      OPEN_INTERVALS.forEach(([oStart, oEnd]) => {
        for (let t = oStart; t < oEnd; t += 30) {
          const emptyW = [];
          for (let w = 1; w <= 5; w++) {
            const covered = schedule[canon][day][w].some(s => s.start <= t && s.end >= t + 30);
            if (!covered) emptyW.push(w);
          }
          if (emptyW.length > 0) {
            slotEmptyWeeks.set(t, emptyW.join(','));
          }
        }
      });

      // 連続する同じ空き週パターンを結合
      OPEN_INTERVALS.forEach(([oStart, oEnd]) => {
        let curStart = null;
        let curPattern = null;
        for (let t = oStart; t <= oEnd; t += 30) {
          const pat = t < oEnd ? (slotEmptyWeeks.get(t) || null) : null;
          if (pat !== curPattern) {
            if (curPattern !== null) {
              const wks = curPattern.split(',').map(Number);
              const rangeStr = `${fmtMin(curStart)}〜${fmtMin(t)}`;
              if (wks.length === 5) {
                weeklyVacancies.push(`${day}曜 ${rangeStr}`);
              } else {
                partialVacancies.push(`${day}曜(第${wks.join('・')}) ${rangeStr}`);
              }
            }
            curStart = t;
            curPattern = pat;
          }
        }
      });
    });

    // 充足シフト表示（重複除去）
    DAYS.forEach(day => {
      const seen = new Set();
      const entries = [];
      for (let w = 1; w <= 5; w++) {
        schedule[canon][day][w].forEach(s => {
          const key = `${s.doc}|${s.type}|${s.hol}|${s.rawWeeks}|${s.start}-${s.end}`;
          if (!seen.has(key)) {
            seen.add(key);
            entries.push(`${s.rawWeeks === '毎週' ? '' : s.rawWeeks + ' '}${fmtMin(s.start)}〜${fmtMin(s.end)} ${s.doc}(${s.type}・${s.hol})`);
          }
        });
      }
      if (entries.length) {
        Logger.log('  [充足 %s] %s', day, entries.join(' ／ '));
      }
    });

    Logger.log('  👉 毎週空き: %s', weeklyVacancies.length ? weeklyVacancies.join('、 ') : 'なし');
    if (partialVacancies.length) {
      Logger.log('  👉 第N週空き: %s', partialVacancies.join('、 '));
    }
  });
}