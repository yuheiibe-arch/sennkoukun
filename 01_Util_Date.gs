/**
 * 役割: 年度・期の自動判定（永続運用対応）、日付フォーマット、回答期限日時パース・残り日数判定、第N週判定、実働時間の計算
 * 依存するファイル: 00_Config.gs
 */
const UtilDate = (() => {
  const TZ = 'Asia/Tokyo';
  const WEEKDAYS_JA = ['日', '月', '火', '水', '木', '金', '土'];

  function pad2(n) {
    return String(Number(n) || 0).padStart(2, '0');
  }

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
    const mo = pad2(m[2]);
    const d = pad2(m[3]);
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

  /**
   * 回答期限セルまたは入力文字列（Date / '2027/01/20' / '2027/01/20 23:59' / '2027-01-20T18:00'）を解析し、
   * 表示用ラベル・残り日数・自動ロック（期限切れ）状態を返す。
   * ※日付のみ（時刻省略またはスプシ自動変換の00:00:00）の場合は、その日の「23:59:59」まで有効とする。
   */
  function parseDeadlineInfo(rawVal, nowDateOpt) {
    const empty = {
      hasDeadline: false,
      ymdHm: '',
      isoLocal: '',
      displayLabel: '',
      shortLabel: '',
      deadlineMs: null,
      isExpired: false,
      isUrgent: false,
      remainText: ''
    };
    if (rawVal === null || rawVal === undefined || rawVal === '') return empty;

    let y = 0, mo = 0, d = 0, hh = 23, mm = 59, ss = 59;

    if (Object.prototype.toString.call(rawVal) === '[object Date]') {
      if (isNaN(rawVal.getTime())) return empty;
      const fmt = Utilities.formatDate(rawVal, TZ, 'yyyy-MM-dd-HH-mm-ss').split('-').map(Number);
      y = fmt[0]; mo = fmt[1]; d = fmt[2];
      if (fmt[3] === 0 && fmt[4] === 0 && fmt[5] === 0) {
        hh = 23; mm = 59; ss = 59;
      } else {
        hh = fmt[3]; mm = fmt[4]; ss = fmt[5] > 0 ? fmt[5] : 59;
      }
    } else {
      const s = String(rawVal).normalize('NFKC').trim()
        .replace(/年|月/g, '/')
        .replace(/日/g, ' ')
        .replace(/T/i, ' ')
        .replace(/\s+/g, ' ')
        .trim();
      if (!s) return empty;
      const m = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})(?:\s+(\d{1,2})[:：](\d{1,2})(?:[:：](\d{1,2}))?)?/);
      if (!m) return empty;
      y = Number(m[1]);
      mo = Number(m[2]);
      d = Number(m[3]);
      if (m[4] !== undefined && m[5] !== undefined) {
        hh = Math.min(23, Math.max(0, Number(m[4])));
        mm = Math.min(59, Math.max(0, Number(m[5])));
        ss = m[6] !== undefined ? Math.min(59, Math.max(0, Number(m[6]))) : 59;
      } else {
        hh = 23; mm = 59; ss = 59;
      }
    }

    const dt = new Date(y, mo - 1, d, hh, mm, ss, 999);
    if (isNaN(dt.getTime())) return empty;

    const now = nowDateOpt || new Date();
    const deadlineMs = dt.getTime();
    const diffMs = deadlineMs - now.getTime();
    const isExpired = diffMs < 0;
    const dowJa = WEEKDAYS_JA[dt.getDay()];

    const ymdStr = `${y}-${pad2(mo)}-${pad2(d)}`;
    const nowYmd = toYmd(now);
    let isUrgent = false;
    let remainText = '';

    if (isExpired) {
      remainText = '受付終了';
    } else if (nowYmd === ymdStr) {
      isUrgent = true;
      const remH = Math.floor(diffMs / 3600000);
      remainText = remH >= 1 ? `本日締切（残り約${remH}時間）` : '本日締切（まもなく終了）';
    } else {
      const dNow = parseYmd(nowYmd);
      const dEnd = parseYmd(ymdStr);
      const dayDiff = (dNow && dEnd) ? Math.max(1, Math.round((dEnd.getTime() - dNow.getTime()) / 86400000)) : 1;
      if (dayDiff === 1) {
        isUrgent = true;
        remainText = '明日締切';
      } else if (dayDiff <= 3) {
        isUrgent = true;
        remainText = `あと${dayDiff}日`;
      } else {
        isUrgent = false;
        remainText = `あと${dayDiff}日`;
      }
    }

    return {
      hasDeadline: true,
      ymdHm: `${y}/${pad2(mo)}/${pad2(d)} ${pad2(hh)}:${pad2(mm)}`,
      isoLocal: `${y}-${pad2(mo)}-${pad2(d)}T${pad2(hh)}:${pad2(mm)}`,
      displayLabel: `${y}年${mo}月${d}日（${dowJa}）${pad2(hh)}:${pad2(mm)}`,
      shortLabel: `${mo}/${d}（${dowJa}）${pad2(hh)}:${pad2(mm)}`,
      deadlineMs,
      isExpired,
      isUrgent,
      remainText
    };
  }

  /** 曜日番号(0=日..6=土)と日本語曜日・第N週(1..5)を返す */
  function getDayMeta(ymd) {
    const dt = parseYmd(ymd);
    if (!dt) return null;
    const dow = dt.getDay();
    const dayOfMonth = dt.getDate();
    const nthWeek = Math.floor((dayOfMonth - 1) / 7) + 1;
    const mmdd = ymd.slice(5);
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

  function expandWorkHours(startHour, endHour) {
    const hours = [];
    for (let h = startHour; h < endHour; h++) {
      if (h >= Config.RULES.BREAK_START && h < Config.RULES.BREAK_END) continue;
      hours.push(h);
    }
    return hours;
  }

  function hasHourOverlap(startA, endA, startB, endB) {
    const setA = new Set(expandWorkHours(Number(startA), Number(endA)));
    const hoursB = expandWorkHours(Number(startB), Number(endB));
    return hoursB.some(h => setA.has(h));
  }

  function nowTimestamp() {
    return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss');
  }

  return Object.freeze({
    toYmd,
    toSlashYmd,
    parseYmd,
    parseDeadlineInfo,
    getDayMeta,
    resolveTargetPeriod,
    enumerateDates,
    expandWorkHours,
    hasHourOverlap,
    nowTimestamp
  });
})();