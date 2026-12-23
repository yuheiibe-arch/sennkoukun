/**
 * 役割: 医師ごとの契約レコード・勤務備考・勤怠シートを統合し、期間内の日別勤務スケジュール（ownSlotsByDate）、
 *       定期非常勤の月別契約時間（contractHoursByMonth）・スポット上限（spotLimitByMonth = 80 - 契約時間）を構築・キャッシュする
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Doctor.gs, 10_Repo_Master.gs,
 *       10_Repo_Calendar.gs, 20_Domain_NoteParser.gs, 22_Svc_WorkdayAttendance.gs, 30_Svc_Slots.gs
 */
const SvcWorkdayProfile = (() => {
  const PROFILE_CACHE_PREFIX = 'DOC_WD_PROF_V8_';
  const RECORDS_CACHE_PREFIX = 'DOC_SHIFT_RECS_V8_';
  const CACHE_TTL_SEC = 900;

  function normalizeMedId(val) {
    return String(val === null || val === undefined ? '' : val)
      .normalize('NFKC')
      .replace(/\.0+$/, '')
      .replace(/[^0-9]/g, '')
      .replace(/^0+/, '');
  }

  function buildSourceSignature(ss) {
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ss);
    const idKanto = (UtilText.parseSpreadsheetUrl(urls.kantoUrl).spreadsheetId || '').slice(0, 8);
    const idKansai = (UtilText.parseSpreadsheetUrl(urls.kansaiUrl).spreadsheetId || '').slice(0, 8);
    return `${idKanto}_${idKansai}`;
  }

  function matchesBiweeklyAnchor(ymd, anchorYmd) {
    if (!anchorYmd) return true;
    const d1 = UtilDate.parseYmd(ymd);
    const d0 = UtilDate.parseYmd(anchorYmd);
    if (!d1 || !d0) return true;
    const diffDays = Math.round((d1.getTime() - d0.getTime()) / 86400000);
    return diffDays >= 0 && (diffDays % 14 === 0);
  }

  function loadDoctorRecordsCached(period, ss, srcSig) {
    const cache = CacheService.getScriptCache();
    const recKey = `${RECORDS_CACHE_PREFIX}${period.fiscalYear}_${period.term}_${srcSig}`;
    try {
      const hit = cache.get(recKey);
      if (hit) {
        const parsed = JSON.parse(hit);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (e) {}

    const docRes = RepoDoctor.loadDoctorShiftRecords(period, ss);
    const records = docRes.records || [];
    try {
      const json = JSON.stringify(records);
      if (json.length < 95000) {
        cache.put(recKey, json, CACHE_TTL_SEC);
      }
    } catch (e) {}
    return records;
  }

  function buildEmptyProfile(normLic) {
    return {
      licenseNo: normLic || '',
      empType: '',
      isFullTime: false,
      isPartTime: false,
      isExistingWorker: false,
      showWage: true,
      ownSlotsByDate: {},
      contractHoursByMonth: {},
      spotLimitByMonth: {}
    };
  }

  function mergeSlotListUnique(baseList, addList) {
    const out = Array.isArray(baseList) ? baseList.slice() : [];
    (addList || []).forEach(sl => {
      if (!sl) return;
      const dup = out.some(ex =>
        ex.baseKey === sl.baseKey && Number(ex.startHour) === Number(sl.startHour) && Number(ex.endHour) === Number(sl.endHour)
      );
      if (!dup) out.push(sl);
    });
    return out;
  }

  function getDoctorWorkdayProfile(licenseNo, periodOpt, holidayMapOpt) {
    const normLic = normalizeMedId(licenseNo);
    const ctx = SvcSlots.getCurrentContext();
    const period = periodOpt || ctx.period;
    const monthlyCap = Number((Config && Config.RULES && Config.RULES.MONTHLY_LIMIT_HOURS) || 80);

    if (!normLic) {
      return buildEmptyProfile('');
    }

    const srcSig = buildSourceSignature(ctx.ss);
    const cacheKey = `${PROFILE_CACHE_PREFIX}${period.matrixSheetName}_${srcSig}_${normLic}`;
    const cache = CacheService.getScriptCache();
    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && parsed.licenseNo === normLic) return parsed;
      }
    } catch (e) {}

    const allRecords = loadDoctorRecordsCached(period, ctx.ss, srcSig);
    const matched = allRecords.filter(r => {
      if (normalizeMedId(r.licenseNo) !== normLic) return false;
      const joinOk = !r.joinDate || r.joinDate <= period.endYmd;
      const leaveOk = !r.leaveDate || r.leaveDate >= period.startYmd;
      return joinOk && leaveOk;
    });

    if (matched.length === 0) {
      const spotProfile = buildEmptyProfile(normLic);
      try {
        cache.put(cacheKey, JSON.stringify(spotProfile), CACHE_TTL_SEC);
      } catch (e) {}
      return spotProfile;
    }

    const holidayMap = holidayMapOpt || RepoCalendar.getHolidayMap(period, ctx.ss).map || {};
    const baseInfo = RepoMaster.loadBases(ctx.ss);

    const remarksSlotsByDate = {};
    const partTimeContractSlotsByDate = {};
    let isFullTime = false;
    let isPartTime = false;
    let primaryDept = '小児科';
    const matchedEmpTypes = [];

    const rawNameByFallbackKey = {};
    const safeResolveBaseKey = (rawBaseName, dept) => {
      const direct = baseInfo.resolveBaseKey(rawBaseName, dept);
      if (direct) return direct;

      const parts = String(rawBaseName || '').split(/[\/／]/).map(s => UtilText.cleanText(s)).filter(Boolean);
      for (let i = 0; i < parts.length; i++) {
        const hit = baseInfo.resolveBaseKey(parts[i], dept);
        if (hit) return hit;
      }

      const cleanRaw = UtilText.cleanText(rawBaseName) || '自院';
      const fbKey = `__OWN__${cleanRaw}__${dept || ''}`;
      rawNameByFallbackKey[fbKey] = cleanRaw;
      return fbKey;
    };

    const dates = UtilDate.enumerateDates(period.startYmd, period.endYmd);

    matched.forEach(rec => {
      if (rec.dept) primaryDept = rec.dept;
      const recIsFull = rec.empType === '常勤';
      const recIsPart = rec.empType === '定期非常勤';
      if (recIsFull) {
        isFullTime = true;
        if (!matchedEmpTypes.includes('常勤')) matchedEmpTypes.push('常勤');
      }
      if (recIsPart) {
        isPartTime = true;
        if (!matchedEmpTypes.includes('定期非常勤')) matchedEmpTypes.push('定期非常勤');
      }

      const parsed = NoteParser.parseDoctorRecord(rec, safeResolveBaseKey, baseInfo.baseByKey);

      dates.forEach(ymd => {
        const dm = UtilDate.getDayMeta(ymd);
        if (!dm) return;
        const isHol = Boolean(holidayMap[ymd]);

        (parsed.blocks || []).forEach(b => {
          if (ymd < b.startYmd || ymd > b.endYmd) return;
          if (b.joinDate && ymd < b.joinDate) return;
          if (b.leaveDate && ymd > b.leaveDate) return;
          if (dm.isYearEnd && !b.yearEndWork) return;
          if (!dm.isYearEnd && isHol && !b.holidayWork) return;

          (b.shifts || []).forEach(sh => {
            if (!sh.dows.includes(dm.dow) || !sh.weeks.includes(dm.nthWeek)) return;
            if (sh.biweeklyAnchorYmd && !matchesBiweeklyAnchor(ymd, sh.biweeklyAnchorYmd)) return;

            const baseObj = baseInfo.baseByKey[sh.baseKey];
            const dispName = baseObj
              ? (baseObj.canonical || baseObj.displayName || sh.baseKey)
              : (rawNameByFallbackKey[sh.baseKey] || '自院');

            const slotItem = {
              baseKey: baseObj ? baseObj.baseKey : sh.baseKey,
              displayName: dispName,
              startHour: sh.startHour,
              endHour: sh.endHour,
              startMin: sh.startHour * 60,
              endMin: sh.endHour * 60
            };

            remarksSlotsByDate[ymd] = mergeSlotListUnique(remarksSlotsByDate[ymd], [slotItem]);
            if (recIsPart) {
              partTimeContractSlotsByDate[ymd] = mergeSlotListUnique(partTimeContractSlotsByDate[ymd], [slotItem]);
            }
          });
        });
      });
    });

    const ownSlotsByDate = {};
    Object.keys(remarksSlotsByDate).forEach(ymd => {
      ownSlotsByDate[ymd] = remarksSlotsByDate[ymd].slice();
    });

    if (typeof SvcWorkdayAttendance !== 'undefined' && typeof SvcWorkdayAttendance.loadDoctorAttendanceSlots === 'function') {
      const attRes = SvcWorkdayAttendance.loadDoctorAttendanceSlots(
        normLic, period, baseInfo, primaryDept, safeResolveBaseKey, rawNameByFallbackKey, ctx.ss, matchedEmpTypes
      );

      if (attRes.foundDoctorColumn) {
        Object.keys(attRes.slotsByDate || {}).forEach(ymd => {
          ownSlotsByDate[ymd] = mergeSlotListUnique(ownSlotsByDate[ymd], attRes.slotsByDate[ymd]);
        });
        Object.keys(attRes.subSlotsByDate || {}).forEach(ymd => {
          ownSlotsByDate[ymd] = mergeSlotListUnique(ownSlotsByDate[ymd], attRes.subSlotsByDate[ymd]);
        });
      }
    }

    const contractHoursByMonth = {};
    const spotLimitByMonth = {};
    const targetMonths = Array.isArray(period.months) ? period.months : [];

    if (!isFullTime && isPartTime) {
      targetMonths.forEach(ym => { contractHoursByMonth[ym] = 0; });
      Object.keys(partTimeContractSlotsByDate).forEach(ymd => {
        const ym = String(ymd).slice(0, 7);
        const daySlots = partTimeContractSlotsByDate[ymd] || [];
        daySlots.forEach(sl => {
          const hrs = UtilDate.expandWorkHours(Number(sl.startHour), Number(sl.endHour)).length;
          contractHoursByMonth[ym] = (contractHoursByMonth[ym] || 0) + hrs;
        });
      });
      Object.keys(contractHoursByMonth).forEach(ym => {
        spotLimitByMonth[ym] = Math.max(0, monthlyCap - Number(contractHoursByMonth[ym] || 0));
      });
    }

    const empType = isFullTime ? '常勤' : (isPartTime ? '定期非常勤' : '');
    const isExistingWorker = Boolean(isFullTime || isPartTime || Object.keys(ownSlotsByDate).length > 0);
    const profile = {
      licenseNo: normLic,
      empType,
      isFullTime,
      isPartTime,
      isExistingWorker,
      showWage: !isFullTime,
      ownSlotsByDate,
      contractHoursByMonth,
      spotLimitByMonth
    };

    try {
      const json = JSON.stringify(profile);
      if (json.length < 95000) {
        cache.put(cacheKey, json, CACHE_TTL_SEC);
      }
    } catch (e) {}

    return profile;
  }

  return Object.freeze({
    getDoctorWorkdayProfile
  });
})();