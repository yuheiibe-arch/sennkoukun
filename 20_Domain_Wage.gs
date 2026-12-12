/**
 * 役割: 拠点×日付×時間帯に対する時給・日給の計算、および年末年始(12/29-1/3)・土曜祝日の仮時給判定
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs
 */
const DomainWage = (() => {
  /** 拠点に対応する時給テーブル（第1優先: クリニックNo＋診療科 → 第2優先: 正規拠点名＋診療科）を取得する */
  function findRatesForBase(baseObj, wageTable) {
    if (!wageTable) return null;
    if (baseObj.clinicNo) {
      const byId = wageTable.byClinicIdDept[`${baseObj.clinicNo}__${baseObj.dept}`];
      if (byId) return byId;
    }
    return wageTable.byNameDept[baseObj.baseKey] || null;
  }

  /**
   * 日付メタ情報と祝日マップから給与計算上の曜日区分（wd / sat / hol）と仮時給フラグを判定する
   * ・年末年始（12/29〜1/3）および土曜日の祝日は「日祝」単価で仮計算し、仮時給フラグ＝TRUEとする
   */
  function classifyWageDay(dayMeta, holidayMap) {
    const isHoliday = Boolean(holidayMap && holidayMap[dayMeta.ymd]);
    const isSatHoliday = (dayMeta.dow === 6 && isHoliday);
    const isProvisional = Boolean(dayMeta.isYearEnd || isSatHoliday);

    let dayCategory = 'wd';
    if (dayMeta.isYearEnd || isHoliday || dayMeta.dow === 0) {
      dayCategory = 'hol';
    } else if (dayMeta.dow === 6) {
      dayCategory = 'sat';
    }
    return { dayCategory, isProvisional, isHoliday, holidayName: isHoliday ? holidayMap[dayMeta.ymd] : '' };
  }

  /** 1時間単位の時刻 h (9..20) が 午前(am) / 午後(pm) / 夜間(nt) のどれに当たるか返す */
  function hourToBand(h) {
    if (h < 13) return 'am';
    if (h < 18) return 'pm';
    return 'nt';
  }

  /**
   * 指定された時間帯(startHour〜endHour)の日給・最小/最大時給・内訳テキスト・仮時給表示を算出する
   */
  function calculateSlotWage(baseObj, dayMeta, startHour, endHour, wageTable, holidayMap, provRefMap) {
    const workHours = UtilDate.expandWorkHours(startHour, endHour);
    const hoursCount = workHours.length;
    const { dayCategory, isProvisional } = classifyWageDay(dayMeta, holidayMap);
    const rates = findRatesForBase(baseObj, wageTable);

    const refMap = provRefMap || Config.RULES.PROVISIONAL_WAGE_REF;
    const refHourly = refMap[baseObj.area] || 20000;

    if (!rates) {
      return {
        isRegistered: false,
        hours: hoursCount,
        dailyWage: null,
        minHourly: null,
        maxHourly: null,
        isProvisional,
        provisionalRefHourly: isProvisional ? refHourly : null,
        dailyLabel: '日給：別途ご案内',
        hourlyLabel: '時給：別途ご案内',
        detailText: '時給未登録（別途ご案内）'
      };
    }

    const dayRates = rates[dayCategory];
    let total = 0;
    let minH = Infinity;
    let maxH = 0;
    const bandCounts = { am: 0, pm: 0, nt: 0 };

    workHours.forEach(h => {
      const band = hourToBand(h);
      const r = dayRates[band] || 0;
      total += r;
      bandCounts[band]++;
      if (r < minH) minH = r;
      if (r > maxH) maxH = r;
    });

    const fmt = n => Number(n).toLocaleString('ja-JP');
    const hourlyRange = minH === maxH ? `${fmt(minH)}円` : `${fmt(minH)}〜${fmt(maxH)}円`;
    const parts = [];
    if (bandCounts.am > 0) parts.push(`午前${fmt(dayRates.am)}円×${bandCounts.am}h`);
    if (bandCounts.pm > 0) parts.push(`午後${fmt(dayRates.pm)}円×${bandCounts.pm}h`);
    if (bandCounts.nt > 0) parts.push(`夜間${fmt(dayRates.nt)}円×${bandCounts.nt}h`);

    const provNote = isProvisional ? `（※昨年度実績：時給${fmt(refHourly)}円）` : '';
    const dailyPrefix = isProvisional ? '仮日給' : '日給';
    const hourlyPrefix = isProvisional ? '仮時給' : '時給';

    return {
      isRegistered: true,
      hours: hoursCount,
      dailyWage: total,
      minHourly: minH,
      maxHourly: maxH,
      isProvisional,
      provisionalRefHourly: isProvisional ? refHourly : null,
      dailyLabel: `${dailyPrefix}：${fmt(total)}円${provNote}`,
      hourlyLabel: `${hourlyPrefix}：${hourlyRange}`,
      detailText: parts.join('＋') + (isProvisional ? ` [仮時給/昨年度実績${fmt(refHourly)}円]` : '')
    };
  }

  return Object.freeze({
    findRatesForBase,
    classifyWageDay,
    calculateSlotWage
  });
})();