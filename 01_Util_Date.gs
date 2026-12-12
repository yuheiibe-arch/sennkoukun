/**
 * 役割: 年度・期の自動判定（永続運用対応）、日付フォーマット、第N週判定、実働時間の計算
 * 依存するファイル: 00_Config.gs
 */
const UtilDate = (() => {
  const TZ = 'Asia/Tokyo';
  const WEEKDAYS_JA = ['日', '月', '火', '水', '木', '金', '土'];

  /** Dateまたは日付文字列を 'YYYY-MM-DD' に正規化する */
  function toYmd(input) {
    if (!input) return '';
    if (Object.prototype.toString.call(input) === '[object Date]') {
      if (isNaN(input.getTime())) return '';
      return Utilities.formatDate(input, TZ, 'yyyy-MM-dd');
    }
    const s = String(input).trim()
      .replace(/[年月]/g, '/')
      .replace(/日/g, '')
      .replace(/\./g, '/')
      .replace(/-/g, '/');
    const m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})/);
    if (!m) return '';
    const y = Number(m[1]);
    const mo = String(Number(m[2])).padStart(2, '0');
    const d = String(Number(m[3])).padStart(2, '0');
    return `${y}-${mo}-${d}`;
  }

  /** 'YYYY-MM-DD' を 'YYYY/MM/DD' に変換する */
  function toSlashYmd(ymd) {
    const norm = toYmd(ymd);
    return norm ? norm.replace(/-/g, '/') : '';
  }

  /** 'YYYY-MM-DD' からローカルDate（00:00:00）を生成する */
  function parseYmd(ymd) {
    const norm = toYmd(ymd);
    if (!norm) return null;
    const [y, m, d] = norm.split('-').map(Number);
    return new Date(y, m - 1, d, 0, 0, 0, 0);
  }

  /** 曜日番号(0=日..6=土)と日本語曜日・第N週(1..5)を返す */
  function getDayMeta(ymd) {
    const dt = parseYmd(ymd);
    if (!dt) return null;
    const dow = dt.getDay();
    const dayOfMonth = dt.getDate();
    const nthWeek = Math.floor((dayOfMonth - 1) / 7) + 1;
    const mmdd = ymd.slice(5); // 'MM-DD'
    const isYearEnd = (mmdd >= '12-29' || mmdd <= '01-03');
    return {
      ymd,
      year: dt.getFullYear(),
      month: dt.getMonth() + 1,
      day: dayOfMonth,
      ym: ymd.slice(0, 7),
      dow,
      dowJa: WEEKDAYS_JA[dow],
      nthWeek,
      isYearEnd
    };
  }

  /**
   * 実行日および設定シートの上書き値から対象年度・期・期間を算出する
   * ・1〜3月実行: 翌年度の上期（4/1〜9/30）
   * ・7〜9月実行: 当年度の下期（10/1〜翌3/31）
   * ・上記以外: 公開期間外（準備対象として直近の次期を自動セット）
   */
  function resolveTargetPeriod(nowDate, overrideYear, overrideTerm, forceOpen) {
    const now = nowDate || new Date();
    const calYear = Number(Utilities.formatDate(now, TZ, 'yyyy'));
    const calMonth = Number(Utilities.formatDate(now, TZ, 'M'));
    const currentFy = calMonth >= 4 ? calYear : calYear - 1;

    let autoYear = currentFy;
    let autoTerm = '上期';
    let inScheduleWindow = false;

    if (calMonth >= 1 && calMonth <= 3) {
      autoYear = currentFy + 1;
      autoTerm = '上期';
      inScheduleWindow = true;
    } else if (calMonth >= 7 && calMonth <= 9) {
      autoYear = currentFy;
      autoTerm = '下期';
      inScheduleWindow = true;
    } else if (calMonth >= 4 && calMonth <= 6) {
      autoYear = currentFy;
      autoTerm = '下期';
      inScheduleWindow = false;
    } else {
      // 10〜12月は翌年度上期の準備期間
      autoYear = currentFy + 1;
      autoTerm = '上期';
      inScheduleWindow = false;
    }

    const parsedOverrideYear = Number(String(overrideYear || '').trim());
    const fiscalYear = (parsedOverrideYear >= 2020 && parsedOverrideYear <= 2100)
      ? parsedOverrideYear
      : autoYear;

    const cleanTerm = String(overrideTerm || '').trim();
    const term = (cleanTerm === '上期' || cleanTerm === '下期') ? cleanTerm : autoTerm;

    const startYmd = term === '上期'
      ? `${fiscalYear}-04-01`
      : `${fiscalYear}-10-01`;
    const endYmd = term === '上期'
      ? `${fiscalYear}-09-30`
      : `${fiscalYear + 1}-03-31`;
    const startMonth = term === '上期' ? 4 : 10;
    const endMonth = term === '上期' ? 9 : 3;
    const months = term === '上期'
      ? [`${fiscalYear}-04`, `${fiscalYear}-05`, `${fiscalYear}-06`, `${fiscalYear}-07`, `${fiscalYear}-08`, `${fiscalYear}-09`]
      : [`${fiscalYear}-10`, `${fiscalYear}-11`, `${fiscalYear}-12`, `${fiscalYear + 1}-01`, `${fiscalYear + 1}-02`, `${fiscalYear + 1}-03`];

    return {
      fiscalYear,
      term,
      matrixSheetName: `${fiscalYear}${term}`,
      periodLabel: `${fiscalYear}年度${term}（${startMonth}月〜${endMonth}月）`,
      startYmd,
      endYmd,
      startMonth,
      endMonth,
      months,
      inScheduleWindow,
      isOpen: Boolean(inScheduleWindow || forceOpen)
    };
  }

  /** startYmd〜endYmd の全日付('YYYY-MM-DD')配列を生成する */
  function enumerateDates(startYmd, endYmd) {
    const start = parseYmd(startYmd);
    const end = parseYmd(endYmd);
    if (!start || !end || start > end) return [];
    const list = [];
    const cur = new Date(start.getTime());
    while (cur <= end) {
      list.push(toYmd(cur));
      cur.setDate(cur.getDate() + 1);
    }
    return list;
  }

  /** 休憩時間(13-15時)を除いた実働時間リスト(開始時刻の整数配列)を返す */
  function expandWorkHours(startHour, endHour) {
    const hours = [];
    for (let h = startHour; h < endHour; h++) {
      if (h >= Config.RULES.BREAK_START && h < Config.RULES.BREAK_END) continue;
      hours.push(h);
    }
    return hours;
  }

  /** 2つの時間帯が休憩を除いた実働時間で1時間でも重なるか判定する */
  function hasHourOverlap(startA, endA, startB, endB) {
    const setA = new Set(expandWorkHours(Number(startA), Number(endA)));
    const hoursB = expandWorkHours(Number(startB), Number(endB));
    return hoursB.some(h => setA.has(h));
  }

  /** 現在日時を 'YYYY/MM/DD HH:mm:ss' で返す */
  function nowTimestamp() {
    return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss');
  }

  return Object.freeze({
    toYmd,
    toSlashYmd,
    parseYmd,
    getDayMeta,
    resolveTargetPeriod,
    enumerateDates,
    expandWorkHours,
    hasHourOverlap,
    nowTimestamp
  });
})();