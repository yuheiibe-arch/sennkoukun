/**
 * 役割: 対象期間の全日付×拠点の1診目空き枠を算出し、定型パターン＋端数空き枠ボタン付きのカードデータを生成する
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 20_Domain_NoteParser.gs, 20_Domain_Wage.gs
 */
const SlotBuilder = (() => {
  function buildContiguousRanges(freeHourSet, closeHour) {
    const segments = [
      { segStart: 9, segEnd: 13 },
      { segStart: 15, segEnd: closeHour }
    ];
    const ranges = [];
    segments.forEach(({ segStart, segEnd }) => {
      let curStart = null;
      for (let h = segStart; h <= segEnd; h++) {
        const isFree = h < segEnd && freeHourSet.has(h);
        if (isFree && curStart === null) {
          curStart = h;
        } else if (!isFree && curStart !== null) {
          ranges.push({ start: curStart, end: h });
          curStart = null;
        }
      }
    });
    return ranges;
  }

  function buildSelectableOptions(baseObj, dayMeta, freeHourSet, contiguousRanges, wageTable, holidayMap, provRefMap) {
    const templates = baseObj.closeHour === Config.RULES.CLOSE_HOUR_EARLY
      ? Config.RULES.TIME_PATTERNS_EARLY
      : Config.RULES.TIME_PATTERNS_DEFAULT;

    const options = [];
    const coveredRangeKeys = new Set();

    templates.forEach(tpl => {
      const reqHours = UtilDate.expandWorkHours(tpl.start, tpl.end);
      const available = reqHours.length > 0 && reqHours.every(h => freeHourSet.has(h));
      if (!available) return;

      const wage = DomainWage.calculateSlotWage(baseObj, dayMeta, tpl.start, tpl.end, wageTable, holidayMap, provRefMap);
      coveredRangeKeys.add(`${tpl.start}-${tpl.end}`);
      options.push({
        id: tpl.id,
        label: tpl.label,
        startHour: tpl.start,
        endHour: tpl.end,
        hours: wage.hours,
        bandTags: getBandTags(tpl.start, tpl.end),
        dailyWage: wage.dailyWage,
        minHourly: wage.minHourly,
        maxHourly: wage.maxHourly,
        isProvisional: wage.isProvisional,
        provisionalRefHourly: wage.provisionalRefHourly,
        dailyLabel: wage.dailyLabel,
        hourlyLabel: wage.hourlyLabel,
        wageDetail: wage.detailText,
        isExactRemainder: false
      });
    });

    contiguousRanges.forEach(rg => {
      const rKey = `${rg.start}-${rg.end}`;
      if (coveredRangeKeys.has(rKey)) return;
      const wage = DomainWage.calculateSlotWage(baseObj, dayMeta, rg.start, rg.end, wageTable, holidayMap, provRefMap);
      options.push({
        id: `rem_${rg.start}_${rg.end}`,
        label: `空き枠 ${rg.start}-${rg.end}`,
        startHour: rg.start,
        endHour: rg.end,
        hours: wage.hours,
        bandTags: getBandTags(rg.start, rg.end),
        dailyWage: wage.dailyWage,
        minHourly: wage.minHourly,
        maxHourly: wage.maxHourly,
        isProvisional: wage.isProvisional,
        provisionalRefHourly: wage.provisionalRefHourly,
        dailyLabel: wage.dailyLabel,
        hourlyLabel: wage.hourlyLabel,
        wageDetail: wage.detailText,
        isExactRemainder: true
      });
    });

    options.sort((a, b) => (a.startHour - b.startHour) || (a.endHour - b.endHour));
    return options;
  }

  function getBandTags(startHour, endHour) {
    const hours = UtilDate.expandWorkHours(startHour, endHour);
    const tags = [];
    if (hours.some(h => h < 13)) tags.push('am');
    if (hours.some(h => h >= 15 && h < 18)) tags.push('pm');
    if (hours.some(h => h >= 18 || (startHour === 17 && endHour === 20))) tags.push('night');
    return tags;
  }

  function buildAllSlots(params) {
    const {
      period, baseInfo, doctorRecords, holidayMap,
      closedMap, excludedMap, publishScope,
      entries, provRefMap, wageTable, showOverlap
    } = params;

    const allDates = UtilDate.enumerateDates(period.startYmd, period.endYmd);
    const dayMetaMap = {};
    allDates.forEach(ymd => { dayMetaMap[ymd] = UtilDate.getDayMeta(ymd); });

    const parseErrors = [];
    const occupiedMap = {};
    const markOccupied = (baseKey, ymd, startH, endH) => {
      const k = `${baseKey}__${ymd}`;
      if (!occupiedMap[k]) occupiedMap[k] = new Set();
      UtilDate.expandWorkHours(startH, endH).forEach(h => occupiedMap[k].add(h));
    };

    doctorRecords.forEach(rec => {
      const { blocks, errors } = NoteParser.parseDoctorRecord(rec, baseInfo.resolveBaseKey, baseInfo.baseByKey);
      errors.forEach(e => parseErrors.push(e));

      blocks.forEach(blk => {
        const effStart = [period.startYmd, blk.startYmd, blk.joinDate || '0000-01-01'].sort().pop();
        const effEnd = [period.endYmd, blk.endYmd, blk.leaveDate || '9999-12-31'].sort()[0];
        if (effStart > effEnd) return;

        allDates.forEach(ymd => {
          if (ymd < effStart || ymd > effEnd) return;
          const dm = dayMetaMap[ymd];
          const isHol = Boolean(holidayMap[ymd]);
          if (dm.isYearEnd && !blk.yearEndWork) return;
          if (isHol && !blk.holidayWork) return;

          blk.shifts.forEach(sh => {
            if (!sh.dows.includes(dm.dow)) return;
            if (!sh.weeks.includes(dm.nthWeek)) return;
            markOccupied(sh.baseKey, ymd, sh.startHour, sh.endHour);
          });
        });
      });
    });

    const pendingHoursMap = {};
    (entries || []).forEach(ent => {
      if (ent.ymd < period.startYmd || ent.ymd > period.endYmd) return;
      if (ent.status === '確定') {
        markOccupied(ent.baseKey, ent.ymd, ent.startHour, ent.endHour);
      } else if (ent.status === '未処理') {
        const k = `${ent.baseKey}__${ent.ymd}`;
        if (!pendingHoursMap[k]) pendingHoursMap[k] = new Set();
        UtilDate.expandWorkHours(ent.startHour, ent.endHour).forEach(h => pendingHoursMap[k].add(h));
      }
    });

    const cards = [];
    baseInfo.bases.forEach(b => {
      if (publishScope === '関西' && b.area !== '関西') return;
      if (publishScope === '関東' && b.area !== '関東') return;

      const allWorkHours = UtilDate.expandWorkHours(Config.RULES.OPEN_HOUR, b.closeHour);
      const isNewInPeriod = Boolean(b.openDate && b.openDate >= period.startYmd && b.openDate <= period.endYmd);

      allDates.forEach(ymd => {
        if (b.openDate && ymd < b.openDate) return;

        const cellKey = `${b.baseKey}__${ymd}`;
        const closedSet = closedMap ? closedMap[cellKey] : null;
        const occSet = occupiedMap[cellKey];
        const exclSet = excludedMap ? excludedMap[cellKey] : null;
        const freeSet = new Set();

        allWorkHours.forEach(h => {
          if (closedSet && closedSet.has(h)) return;
          if (occSet && occSet.has(h)) return;
          if (exclSet && exclSet.has(h)) return;
          freeSet.add(h);
        });
        if (freeSet.size === 0) return;

        const dm = dayMetaMap[ymd];
        const ranges = buildContiguousRanges(freeSet, b.closeHour);
        const options = buildSelectableOptions(b, dm, freeSet, ranges, wageTable, holidayMap, provRefMap);
        if (options.length === 0) return;

        const wageClass = DomainWage.classifyWageDay(dm, holidayMap);
        const pendingSet = pendingHoursMap[cellKey];
        const hasApplicant = Boolean(showOverlap && pendingSet && Array.from(freeSet).some(h => pendingSet.has(h)));

        const maxDaily = options.reduce((mx, o) => (o.dailyWage !== null && o.dailyWage > mx ? o.dailyWage : mx), -1);
        const minHourly = options.reduce((mn, o) => (o.minHourly !== null && o.minHourly < mn ? o.minHourly : mn), Infinity);
        const maxHourly = options.reduce((mx, o) => (o.maxHourly !== null && o.maxHourly > mx ? o.maxHourly : mx), -1);

        cards.push({
          cardId: `${b.baseKey}__${ymd}`,
          baseKey: b.baseKey,
          canonical: b.canonical,
          displayName: b.displayName,
          dept: b.dept,
          area: b.area,
          group: b.group,
          pref: b.pref,
          kana: b.kana,
          openDate: b.openDate,
          openYm: b.openYm,
          isNewOpen: isNewInPeriod,
          isNewOpenMonth: Boolean(b.openYm && b.openYm === dm.ym),
          accessUrl: b.accessUrl,
          lat: b.lat,
          lng: b.lng,
          ymd,
          ym: dm.ym,
          dow: dm.dow,
          dowJa: dm.dowJa,
          isHoliday: wageClass.isHoliday,
          holidayName: wageClass.holidayName,
          isProvisional: wageClass.isProvisional,
          freeSummary: ranges.map(r => `${r.start}:00〜${r.end}:00`).join(' ／ '),
          isFullDayFree: freeSet.size === allWorkHours.length,
          hasApplicant,
          maxDailyWage: maxDaily >= 0 ? maxDaily : null,
          minHourlyWage: minHourly < Infinity ? minHourly : null,
          maxHourlyWage: maxHourly >= 0 ? maxHourly : null,
          options
        });
      });
    });

    return { cards, parseErrors };
  }

  return Object.freeze({
    buildAllSlots
  });
})();