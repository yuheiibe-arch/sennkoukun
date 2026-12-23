/**
 * 役割: 医師シフト・休館日・確定応募から「毎週／第N週／期間限定／祝日のみ」の空き枠パターンを集約生成する（I/Oなし）
 * 依存: 01_Util_Date.gs, 15_Repo_SlotExclusions.gs, 20_Domain_NoteParser.gs
 */
const DomainSlotPatternBuilder = (() => {
  const DOW_ORDER_MON_FIRST = [1, 2, 3, 4, 5, 6, 0];
  const DOW_JA = ['日', '月', '火', '水', '木', '金', '土'];

  function groupHoursByDateSignature(closeHour, sigByHourFn) {
    const segments = [
      { segStart: 9, segEnd: 13 },
      { segStart: 15, segEnd: closeHour }
    ];
    const groups = [];
    segments.forEach(({ segStart, segEnd }) => {
      let curStart = null;
      let curSig = '';
      for (let h = segStart; h <= segEnd; h++) {
        const sig = h < segEnd ? (sigByHourFn(h) || '') : '';
        if (sig !== curSig) {
          if (curSig && curStart !== null) {
            groups.push({ startHour: curStart, endHour: h, ymds: curSig.split(',') });
          }
          curStart = sig ? h : null;
          curSig = sig;
        }
      }
    });
    return groups;
  }

  function buildOccupancyMaps(period, allDates, dayMetaMap, baseInfo, doctorRecords, holidayMap, entries) {
    const staffOccupiedMap = {};
    const parseErrors = [];

    (doctorRecords || []).forEach(rec => {
      const parsed = NoteParser.parseDoctorRecord(rec, baseInfo.resolveBaseKey, baseInfo.baseByKey);
      (parsed.errors || []).forEach(err => parseErrors.push(err));

      (parsed.blocks || []).forEach(blk => {
        const effStart = [period.startYmd, blk.startYmd, blk.joinDate || '0000-01-01'].sort().pop();
        const effEnd = [period.endYmd, blk.endYmd, blk.leaveDate || '9999-12-31'].sort()[0];
        if (effStart > effEnd) return;

        allDates.forEach(ymd => {
          if (ymd < effStart || ymd > effEnd) return;
          const dm = dayMetaMap[ymd];
          const isHol = Boolean(holidayMap[ymd]);
          if (dm.isYearEnd && !blk.yearEndWork) return;
          if (isHol && !blk.holidayWork) return;

          (blk.shifts || []).forEach(sh => {
            if (!sh.dows.includes(dm.dow) || !sh.weeks.includes(dm.nthWeek)) return;
            const k = `${sh.baseKey}__${ymd}`;
            if (!staffOccupiedMap[k]) staffOccupiedMap[k] = new Set();
            UtilDate.expandWorkHours(sh.startHour, sh.endHour).forEach(h => staffOccupiedMap[k].add(h));
          });
        });
      });
    });

    const confirmedMap = {};
    (entries || []).forEach(ent => {
      if (ent.ymd < period.startYmd || ent.ymd > period.endYmd || ent.status !== '確定') return;
      const k = `${ent.baseKey}__${ent.ymd}`;
      if (!confirmedMap[k]) confirmedMap[k] = new Set();
      UtilDate.expandWorkHours(ent.startHour, ent.endHour).forEach(h => confirmedMap[k].add(h));
    });

    return { staffOccupiedMap, confirmedMap, parseErrors };
  }

  function buildPatternsForBases(params) {
    const {
      period, targetBases, baseInfo, doctorRecords,
      holidayMap, closedMap, entries, savedRules, scopeArea
    } = params;

    const allDates = UtilDate.enumerateDates(period.startYmd, period.endYmd);
    const dayMetaMap = {};
    allDates.forEach(ymd => { dayMetaMap[ymd] = UtilDate.getDayMeta(ymd); });

    const { staffOccupiedMap, confirmedMap, parseErrors } = buildOccupancyMaps(
      period, allDates, dayMetaMap, baseInfo, doctorRecords, holidayMap, entries
    );

    const isRawHourFree = (bKey, ymd, h) => {
      const ck = `${bKey}__${ymd}`;
      if (closedMap[ck] && closedMap[ck].has(h)) return false;
      if (staffOccupiedMap[ck] && staffOccupiedMap[ck].has(h)) return false;
      return true;
    };
    const isHourConfirmed = (bKey, ymd, h) => Boolean(confirmedMap[`${bKey}__${ymd}`] && confirmedMap[`${bKey}__${ymd}`].has(h));

    const savedById = {};
    (savedRules || []).forEach(r => { if (r.enabled) savedById[r.ruleId] = r; });
    const matchedRuleIds = new Set();
    const patterns = [];

    const buildDateDetails = (bKey, ymds, startHour, endHour, isSpecialMode) => ymds.map(ymd => {
      const dRuleId = RepoSlotExclusions.buildDateRuleId(bKey, ymd, startHour, endHour);
      const dHit = savedById[dRuleId] || null;
      if (dHit) matchedRuleIds.add(dRuleId);
      const hrs = UtilDate.expandWorkHours(startHour, endHour);
      return {
        ymd,
        dowJa: dayMetaMap[ymd].dowJa,
        isHoliday: Boolean(holidayMap[ymd]),
        holidayName: holidayMap[ymd] || (isSpecialMode && dayMetaMap[ymd].isYearEnd ? '年末年始' : ''),
        confirmed: hrs.some(h => isHourConfirmed(bKey, ymd, h)),
        dateRuleId: dRuleId,
        dateExcluded: Boolean(dHit),
        dateMemo: dHit ? dHit.memo : ''
      };
    });

    targetBases.forEach(b => {
      const openDatesForBase = allDates.filter(ymd => !b.openDate || ymd >= b.openDate);

      DOW_ORDER_MON_FIRST.forEach(dow => {
        const dowDates = openDatesForBase.filter(ymd => dayMetaMap[ymd].dow === dow);
        if (dowDates.length === 0) return;

        const regularDates = dowDates.filter(ymd => !holidayMap[ymd] && !dayMetaMap[ymd].isYearEnd);
        const specialDates = dowDates.filter(ymd => Boolean(holidayMap[ymd]) || dayMetaMap[ymd].isYearEnd);
        const allOpenMonths = Array.from(new Set(regularDates.map(ymd => dayMetaMap[ymd].ym))).sort();

        const regGroups = groupHoursByDateSignature(b.closeHour, h =>
          regularDates.filter(ymd => isRawHourFree(b.baseKey, ymd, h)).join(',')
        );
        const coveredSpecialHourSet = new Set();

        regGroups.forEach(grp => {
          const freeRegYmds = grp.ymds;
          const activeMonths = Array.from(new Set(freeRegYmds.map(ymd => dayMetaMap[ymd].ym))).sort();
          const isPartialMonths = activeMonths.length < allOpenMonths.length;
          const regInActive = regularDates.filter(ymd => activeMonths.includes(dayMetaMap[ymd].ym));

          const presentWeeks = Array.from(new Set(freeRegYmds.map(ymd => dayMetaMap[ymd].nthWeek))).sort((x, y) => x - y);
          const possibleWeeks = Array.from(new Set(regInActive.map(ymd => dayMetaMap[ymd].nthWeek))).sort((x, y) => x - y);

          const nonClosedInActive = regInActive.filter(ymd => {
            const cl = closedMap[`${b.baseKey}__${ymd}`];
            return !cl || !UtilDate.expandWorkHours(grp.startHour, grp.endHour).every(h => cl.has(h));
          });
          const isEveryWeek = presentWeeks.length === possibleWeeks.length && freeRegYmds.length >= nonClosedInActive.length;
          const weeks = isEveryWeek ? [1, 2, 3, 4, 5] : presentWeeks;
          const monthsParam = isPartialMonths ? activeMonths : [];

          const matchingSpecials = specialDates.filter(ymd => {
            const dm = dayMetaMap[ymd];
            if (!weeks.includes(dm.nthWeek)) return false;
            if (isPartialMonths && !activeMonths.includes(dm.ym)) return false;
            return UtilDate.expandWorkHours(grp.startHour, grp.endHour).every(h => isRawHourFree(b.baseKey, ymd, h));
          });
          matchingSpecials.forEach(ymd => {
            UtilDate.expandWorkHours(grp.startHour, grp.endHour).forEach(h => coveredSpecialHourSet.add(`${ymd}__${h}`));
          });

          const targetYmds = freeRegYmds.concat(matchingSpecials).sort();
          const ruleId = RepoSlotExclusions.buildPatternRuleId(b.baseKey, dow, weeks, 'REG', monthsParam, grp.startHour, grp.endHour);

          let hitRule = savedById[ruleId] || (savedRules || []).find(sr =>
            sr.enabled && sr.ruleType === 'PATTERN' && sr.baseKey === b.baseKey &&
            Number(sr.dow) === dow && sr.dayType !== 'HOL_ONLY' &&
            sr.startHour <= grp.startHour && sr.endHour >= grp.endHour &&
            weeks.every(w => (sr.weeks || [1, 2, 3, 4, 5]).includes(w)) &&
            (!sr.months || sr.months.length === 0 || activeMonths.every(m => sr.months.includes(m)))
          ) || null;
          if (hitRule) matchedRuleIds.add(hitRule.ruleId);

          const monthSuffix = isPartialMonths ? `（${activeMonths.map(ym => Number(ym.split('-')[1]) + '月').join('・')}のみ）` : '';
          const dateDetails = buildDateDetails(b.baseKey, targetYmds, grp.startHour, grp.endHour, false);

          patterns.push({
            ruleId, area: b.area, pref: b.pref, baseKey: b.baseKey, baseName: b.canonical, displayName: b.displayName, dept: b.dept,
            category: isPartialMonths ? 'PARTIAL_MONTH' : (isEveryWeek ? 'WEEKLY' : 'NTH_WEEK'),
            dayType: 'REG', dow, dowJa: DOW_JA[dow], weeks, months: monthsParam,
            freqLabel: isEveryWeek ? `毎週${DOW_JA[dow]}曜日${monthSuffix}` : `第${weeks.join('・')}${DOW_JA[dow]}曜日${monthSuffix}`,
            startHour: grp.startHour, endHour: grp.endHour,
            hours: UtilDate.expandWorkHours(grp.startHour, grp.endHour).length,
            timeLabel: `${String(grp.startHour).padStart(2, '0')}:00〜${String(grp.endHour).padStart(2, '0')}:00`,
            dayCount: targetYmds.length,
            confirmedDayCount: dateDetails.filter(d => d.confirmed).length,
            excluded: Boolean(hitRule), memo: hitRule ? (hitRule.memo || '') : '',
            dates: dateDetails
          });
        });

        const holGroups = groupHoursByDateSignature(b.closeHour, h =>
          specialDates.filter(ymd => !coveredSpecialHourSet.has(`${ymd}__${h}`) && isRawHourFree(b.baseKey, ymd, h)).join(',')
        );
        holGroups.forEach(grp => {
          const targetYmds = grp.ymds.slice().sort();
          const ruleId = RepoSlotExclusions.buildPatternRuleId(b.baseKey, dow, [1, 2, 3, 4, 5], 'HOL_ONLY', [], grp.startHour, grp.endHour);
          const hitRule = savedById[ruleId] || null;
          if (hitRule) matchedRuleIds.add(ruleId);
          const dateDetails = buildDateDetails(b.baseKey, targetYmds, grp.startHour, grp.endHour, true);

          patterns.push({
            ruleId, area: b.area, pref: b.pref, baseKey: b.baseKey, baseName: b.canonical, displayName: b.displayName, dept: b.dept,
            category: 'HOLIDAY_ONLY', dayType: 'HOL_ONLY', dow, dowJa: DOW_JA[dow], weeks: [1, 2, 3, 4, 5], months: [],
            freqLabel: `${DOW_JA[dow]}曜日（祝日・年末年始のみ）`,
            startHour: grp.startHour, endHour: grp.endHour,
            hours: UtilDate.expandWorkHours(grp.startHour, grp.endHour).length,
            timeLabel: `${String(grp.startHour).padStart(2, '0')}:00〜${String(grp.endHour).padStart(2, '0')}:00`,
            dayCount: targetYmds.length,
            confirmedDayCount: dateDetails.filter(d => d.confirmed).length,
            excluded: Boolean(hitRule), memo: hitRule ? (hitRule.memo || '') : '',
            dates: dateDetails
          });
        });
      });
    });

    const extraSavedRules = (savedRules || []).filter(r =>
      r.enabled && !matchedRuleIds.has(r.ruleId) && (scopeArea === 'すべて' || !r.area || r.area === scopeArea)
    );

    return { patterns, extraSavedRules, parseErrors };
  }

  return Object.freeze({ buildPatternsForBases });
})();