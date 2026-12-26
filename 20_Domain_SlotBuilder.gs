/**
 * 役割: 対象期間の全日付×拠点の1診目空き枠を算出し、医師不在の孤立端数枠を生まない選択肢付きのカードデータを生成する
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

  /** 指定された空き時間集合が、定型シフトの組み合わせで隙間なく埋め切れるか判定する */
  function canCoverHoursWithTemplates(hourSet, templates) {
    if (!hourSet || hourSet.size === 0) return true;
    const minH = Math.min.apply(null, Array.from(hourSet));
    for (let i = 0; i < templates.length; i++) {
      const tplHours = UtilDate.expandWorkHours(templates[i].start, templates[i].end);
      if (tplHours.indexOf(minH) === -1) continue;
      if (!tplHours.every(h => hourSet.has(h))) continue;

      const nextSet = new Set(hourSet);
      tplHours.forEach(h => nextSet.delete(h));
      if (canCoverHoursWithTemplates(nextSet, templates)) return true;
    }
    return false;
  }

  /**
   * 昼休憩(13-15)を挟んで「12-13(1h)」や「15-17(2h)」など単独募集できない短時間端数がある場合、
   * 休憩前後の連続空きと一体ブロック化して短時間端数の孤立（医師不在）を防ぐ
   */
  function buildEffectiveBlocks(freeHourSet, closeHour, templates) {
    const segRanges = buildContiguousRanges(freeHourSet, closeHour);
    const amEnd13 = segRanges.find(r => r.end === 13) || null;
    const pmStart15 = segRanges.find(r => r.start === 15) || null;

    if (amEnd13 && pmStart15) {
      const amHours = new Set(UtilDate.expandWorkHours(amEnd13.start, amEnd13.end));
      const pmHours = new Set(UtilDate.expandWorkHours(pmStart15.start, pmStart15.end));
      const amStandaloneOk = canCoverHoursWithTemplates(amHours, templates) || amHours.size >= 3;
      const pmStandaloneOk = canCoverHoursWithTemplates(pmHours, templates) || pmHours.size >= 3;

      if (!amStandaloneOk || !pmStandaloneOk) {
        return segRanges
          .filter(r => r !== amEnd13 && r !== pmStart15)
          .concat([{ start: amEnd13.start, end: pmStart15.end }]);
      }
    }
    return segRanges;
  }

  function buildSelectableOptions(baseObj, dayMeta, freeHourSet, contiguousRanges, wageTable, holidayMap, provRefMap) {
    const templates = baseObj.closeHour === Config.RULES.CLOSE_HOUR_EARLY
      ? Config.RULES.TIME_PATTERNS_EARLY
      : Config.RULES.TIME_PATTERNS_DEFAULT;

    const origBlocks = buildEffectiveBlocks(freeHourSet, baseObj.closeHour, templates);
    const origBlockKeys = new Set(origBlocks.map(r => `${r.start}-${r.end}`));

    /** 候補枠(candStart〜candEnd)を採用した際、埋められない端数不在枠が新たに発生しないか検証 */
    function leavesNoOrphanGap(candStart, candEnd) {
      const reqHours = UtilDate.expandWorkHours(candStart, candEnd);
      if (reqHours.length === 0 || !reqHours.every(h => freeHourSet.has(h))) return false;

      const remSet = new Set(freeHourSet);
      reqHours.forEach(h => remSet.delete(h));

      const remBlocks = buildEffectiveBlocks(remSet, baseObj.closeHour, templates);
      for (let i = 0; i < remBlocks.length; i++) {
        const rb = remBlocks[i];
        if (origBlockKeys.has(`${rb.start}-${rb.end}`)) continue;

        const rbHours = new Set(UtilDate.expandWorkHours(rb.start, rb.end));
        const isBridgedDaytime = (rb.start < 13 && rb.end > 15 && rbHours.size >= 4);
        if (!canCoverHoursWithTemplates(rbHours, templates) && !isBridgedDaytime) {
          return false;
        }
      }
      return true;
    }

    const options = [];
    const coveredRangeKeys = new Set();

    function pushOption(id, label, startH, endH, isRemainder) {
      const rKey = `${startH}-${endH}`;
      if (coveredRangeKeys.has(rKey)) return;
      coveredRangeKeys.add(rKey);

      const wage = DomainWage.calculateSlotWage(baseObj, dayMeta, startH, endH, wageTable, holidayMap, provRefMap);
      options.push({
        id,
        label,
        startHour: startH,
        endHour: endH,
        hours: wage.hours,
        bandTags: getBandTags(startH, endH),
        dailyWage: wage.dailyWage,
        minHourly: wage.minHourly,
        maxHourly: wage.maxHourly,
        isProvisional: wage.isProvisional,
        provisionalRefHourly: wage.provisionalRefHourly,
        dailyLabel: wage.dailyLabel,
        hourlyLabel: wage.hourlyLabel,
        wageDetail: wage.detailText,
        isExactRemainder: Boolean(isRemainder)
      });
    }

    templates.forEach(tpl => {
      if (!leavesNoOrphanGap(tpl.start, tpl.end)) return;
      pushOption(tpl.id, tpl.label, tpl.start, tpl.end, false);
    });

    origBlocks.forEach(rg => {
      pushOption(`rem_${rg.start}_${rg.end}`, `空き枠 ${rg.start}-${rg.end}`, rg.start, rg.end, true);
    });

    const amEnd13 = contiguousRanges.find(r => r.end === 13) || null;
    const pmStart15 = contiguousRanges.find(r => r.start === 15) || null;
    if (amEnd13 && pmStart15) {
      const extraBridges = [{ start: amEnd13.start, end: pmStart15.end }];
      if (pmStart15.end === baseObj.closeHour && 18 < baseObj.closeHour) {
        extraBridges.push({ start: amEnd13.start, end: 18 });
      }
      extraBridges.forEach(rg => {
        if (leavesNoOrphanGap(rg.start, rg.end)) {
          pushOption(`rem_${rg.start}_${rg.end}`, `空き枠 ${rg.start}-${rg.end}`, rg.start, rg.end, true);
        }
      });
    }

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