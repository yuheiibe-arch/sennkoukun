/**
 * 役割: 希望集約データの被りフラグ判定、当月確定累計時間の算出、月80h超過アラート、月間集計表データの生成
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs
 */
const DomainOverlap = (() => {
  const STATUS_ACTIVE_FOR_OVERLAP = ['未処理', '確定'];

  /**
   * 応募リスト全体に対し「被りフラグ」と「当月確定累計」を再計算し、80h超過リストと月間集計行を返す
   */
  function evaluateEntries(entries, invitedDoctors, period, limitHoursOpt) {
    const limitHours = Number(limitHoursOpt) || Config.RULES.MONTHLY_LIMIT_HOURS;
    const cloned = entries.map(e => ({ ...e }));

    // 1. 医師×暦月ごとの「確定」合計時間と「審査中（未処理＋未送信見送り）」時間を集計
    const docMonthStats = {}; // `${licenseNo}__${ym}` -> { confirmed, pending }
    cloned.forEach(e => {
      const k = `${e.licenseNo}__${e.ym}`;
      if (!docMonthStats[k]) docMonthStats[k] = { confirmed: 0, pending: 0 };
      if (e.status === '確定') {
        docMonthStats[k].confirmed += Number(e.hours || 0);
      } else if (e.status === '未処理') {
        docMonthStats[k].pending += Number(e.hours || 0);
      }
    });

    // 2. 同じ拠点（正規記載＋診療科）・同じ日付で時間が重なる行の被りフラグ判定（取り下げ・見送りは被り対象外）
    const byBaseDate = {};
    cloned.forEach((e, idx) => {
      const k = `${e.baseKey}__${e.ymd}`;
      if (!byBaseDate[k]) byBaseDate[k] = [];
      byBaseDate[k].push(idx);
    });

    cloned.forEach((e, idx) => {
      const monthKey = `${e.licenseNo}__${e.ym}`;
      e.monthlyConfirmedHours = docMonthStats[monthKey] ? docMonthStats[monthKey].confirmed : 0;

      if (!STATUS_ACTIVE_FOR_OVERLAP.includes(e.status)) {
        e.hasOverlap = false;
        return;
      }
      const peers = byBaseDate[`${e.baseKey}__${e.ymd}`] || [];
      e.hasOverlap = peers.some(otherIdx => {
        if (otherIdx === idx) return false;
        const other = cloned[otherIdx];
        if (!STATUS_ACTIVE_FOR_OVERLAP.includes(other.status)) return false;
        return UtilDate.hasHourOverlap(e.startHour, e.endHour, other.startHour, other.endHour);
      });
    });

    // 3. 80h超過アラート通知リストの作成（例: 「〇〇先生 4月：84h／80h 超過」）
    const overLimitAlerts = [];
    const seenAlert = new Set();
    cloned.forEach(e => {
      if (e.status !== '確定') return;
      if (e.monthlyConfirmedHours > limitHours) {
        const alertKey = `${e.licenseNo}__${e.ym}`;
        if (seenAlert.has(alertKey)) return;
        seenAlert.add(alertKey);
        const mNum = Number(e.ym.split('-')[1]);
        overLimitAlerts.push(`${e.name}先生 ${mNum}月：${e.monthlyConfirmedHours}h／${limitHours}h 超過`);
      }
    });

    // 4. 月間集計シート用データの構築（対象期間の6ヶ月×応募または招待がある医師）
    const months = period ? period.months : [...new Set(cloned.map(e => e.ym))].sort();
    const docMetaMap = {};
    (invitedDoctors || []).forEach(d => {
      docMetaMap[d.licenseNo] = { name: d.name, area: d.area, dept: d.dept };
    });
    cloned.forEach(e => {
      if (!docMetaMap[e.licenseNo]) {
        docMetaMap[e.licenseNo] = { name: e.name, area: e.area, dept: e.dept };
      }
    });

    const monthlySummaryRows = [];
    Object.keys(docMetaMap).forEach(lic => {
      const meta = docMetaMap[lic];
      months.forEach(ym => {
        const st = docMonthStats[`${lic}__${ym}`] || { confirmed: 0, pending: 0 };
        if (st.confirmed === 0 && st.pending === 0) return;
        const remain = Math.max(0, limitHours - st.confirmed);
        const isOver = st.confirmed > limitHours;
        monthlySummaryRows.push([
          lic, meta.name, meta.area, meta.dept, ym,
          st.confirmed, st.pending, remain, isOver ? '超過' : ''
        ]);
      });
    });

    return { entries: cloned, overLimitAlerts, monthlySummaryRows };
  }

  /** 希望集約シートの標準ソート順（日付 → 拠点 → 開始時刻 → 送信日時）に並び替える */
  function sortEntriesForReview(entries) {
    const collator = new Intl.Collator('ja');
    return [...entries].sort((a, b) => {
      if (a.ymd !== b.ymd) return a.ymd < b.ymd ? -1 : 1;
      const baseCmp = collator.compare(`${a.base}_${a.dept}`, `${b.base}_${b.dept}`);
      if (baseCmp !== 0) return baseCmp;
      if (a.startHour !== b.startHour) return a.startHour - b.startHour;
      if (a.endHour !== b.endHour) return a.endHour - b.endHour;
      return a.submittedAt < b.submittedAt ? -1 : 1;
    });
  }

  return Object.freeze({
    evaluateEntries,
    sortEntriesForReview
  });
})();