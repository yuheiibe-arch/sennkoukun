/**
 * 役割: 医師ごとの契約レコード・勤務備考・勤怠シートを統合し、日別勤務スケジュール（ownSlotsByDate）、
 *       契約シフト表示情報、雇用形態（常勤／定非／スポット）に基づく時給表示可否・月別上限を構築する
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Doctor.gs, 10_Repo_Entry.gs, 10_Repo_Master.gs,
 *       10_Repo_Calendar.gs, 12_Repo_DoctorEmpType.gs, 20_Domain_NoteParser.gs, 20_Domain_Wage.gs,
 *       22_Svc_WorkdayAttendance.gs, 24_Svc_ContractSummary.gs, 30_Svc_Slots.gs
 */
const SvcWorkdayProfile = (() => {
  const PROFILE_CACHE_PREFIX = 'DOC_WD_PROF_V12_';
  const CACHE_TTL_SEC = 900;

  function normalizeMedId(val) {
    return RepoDoctorEmpType.normalizeLic(val);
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

  function parseCustomHourlyRate(raw) {
    const s = UtilText.cleanText(raw);
    if (!s || s.includes('時給表')) return null;
    const m = s.match(/^(?:時給|一律)?\s*[¥￥]?\s*(\d{1,3}(?:,\d{3})+|\d{4,5})\s*円?$/);
    if (!m) return null;
    const num = Number(m[1].replace(/,/g, ''));
    return (!isNaN(num) && num >= 3000 && num <= 100000) ? num : null;
  }

  function buildEmptyProfile(normLic, empTypeOpt) {
    const emp = RepoDoctorEmpType.normalizeEmpType(empTypeOpt) || 'スポット';
    const isFt = emp === '常勤';
    const isPt = emp === '定非';
    return {
      licenseNo: normLic || '',
      empType: isFt ? '常勤' : (isPt ? '定期非常勤' : ''),
      empTypeCode: emp,
      isFullTime: isFt,
      isPartTime: isPt,
      isExistingWorker: Boolean(isFt || isPt),
      showWage: !isFt,
      contractBlocks: [],
      contractText: '',
      ownSlotsByDate: {},
      contractHoursByMonth: {},
      contractWageByMonth: {},
      contractWageHasAnyByMonth: {},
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

  function findInvitedRecord(normLic, ss) {
    try {
      const invited = RepoEntry.getInvitedDoctors(ss);
      return invited.find(d => normalizeMedId(d.licenseNo) === normLic) || null;
    } catch (e) {
      return null;
    }
  }

  function getDoctorWorkdayProfile(licenseNo, periodOpt, holidayMapOpt) {
    const normLic = normalizeMedId(licenseNo);
    const ctx = SvcSlots.getCurrentContext();
    const period = periodOpt || ctx.period;
    const monthlyCap = Number((Config && Config.RULES && Config.RULES.MONTHLY_LIMIT_HOURS) || 80);

    if (!normLic) return buildEmptyProfile('', 'スポット');

    const invDoc = findInvitedRecord(normLic, ctx.ss);
    const explicitEmp = invDoc ? invDoc.empTypeRaw : '';
    const invName = invDoc ? invDoc.name : '';

    const srcSig = `${buildSourceSignature(ctx.ss)}_${explicitEmp || 'AUTO'}`;
    const cacheKey = `${PROFILE_CACHE_PREFIX}${period.matrixSheetName}_${srcSig}_${normLic}`;
    const cache = CacheService.getScriptCache();
    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && parsed.licenseNo === normLic) return parsed;
      }
    } catch (e) {}

    const matched = SvcContractSummary.resolveMatchedDoctorRecords(normLic, period, ctx.ss, invName);

    const mirrorDetectedEmp = matched.some(r => r.empType === '常勤')
      ? '常勤'
      : (matched.some(r => r.empType === '定期非常勤') ? '定非' : 'スポット');

    // 招待医師シートの「雇用形態」カラムに指定があればそれを採用し、空欄ならミラー判定（常勤／定非／スポット）を採用
    const effectiveEmp = explicitEmp || mirrorDetectedEmp;
    const isFullTime = effectiveEmp === '常勤';
    const isPartTime = !isFullTime && effectiveEmp === '定非';

    if (matched.length === 0) {
      const fallbackProfile = buildEmptyProfile(normLic, effectiveEmp);
      try { cache.put(cacheKey, JSON.stringify(fallbackProfile), CACHE_TTL_SEC); } catch (e) {}
      return fallbackProfile;
    }

    const holidayMap = holidayMapOpt || RepoCalendar.getHolidayMap(period, ctx.ss).map || {};
    const baseInfo = RepoMaster.loadBases(ctx.ss);

    const remarksSlotsByDate = {};
    const partTimeContractSlotsByDate = {};
    let primaryDept = (invDoc && invDoc.dept) || '小児科';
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
      if (rec.empType === '常勤' && !matchedEmpTypes.includes('常勤')) matchedEmpTypes.push('常勤');
      if (rec.empType === '定期非常勤' && !matchedEmpTypes.includes('定期非常勤')) matchedEmpTypes.push('定期非常勤');

      const recIsPart = rec.empType === '定期非常勤';
      const customHourly = recIsPart ? parseCustomHourlyRate(rec.contractHourlyRaw) : null;
      const recForParse = Object.assign({}, rec, { allowedArea: '' });
      const parsed = NoteParser.parseDoctorRecord(recForParse, safeResolveBaseKey, baseInfo.baseByKey);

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
              const partItem = Object.assign({}, slotItem, { customHourly });
              partTimeContractSlotsByDate[ymd] = mergeSlotListUnique(partTimeContractSlotsByDate[ymd], [partItem]);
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
    const contractWageByMonth = {};
    const contractWageHasAnyByMonth = {};
    const spotLimitByMonth = {};
    const targetMonths = Array.isArray(period.months) ? period.months : [];

    if (!isFullTime && isPartTime) {
      const wageTable = RepoMaster.loadWageTable(period, baseInfo, ctx.ss);
      targetMonths.forEach(ym => {
        contractHoursByMonth[ym] = 0;
        contractWageByMonth[ym] = 0;
        contractWageHasAnyByMonth[ym] = false;
      });

      Object.keys(partTimeContractSlotsByDate).forEach(ymd => {
        const ym = String(ymd).slice(0, 7);
        const dm = UtilDate.getDayMeta(ymd);
        (partTimeContractSlotsByDate[ymd] || []).forEach(sl => {
          const sH = Number(sl.startHour);
          const eH = Number(sl.endHour);
          const hrs = UtilDate.expandWorkHours(sH, eH).length;
          contractHoursByMonth[ym] = (contractHoursByMonth[ym] || 0) + hrs;

          if (sl.customHourly && hrs > 0) {
            contractWageByMonth[ym] = (contractWageByMonth[ym] || 0) + (hrs * Number(sl.customHourly));
            contractWageHasAnyByMonth[ym] = true;
          } else if (dm && baseInfo.baseByKey[sl.baseKey] && typeof DomainWage !== 'undefined') {
            const w = DomainWage.calculateSlotWage(
              baseInfo.baseByKey[sl.baseKey], dm, sH, eH, wageTable, holidayMap, ctx.provRefMap
            );
            if (w && w.dailyWage !== null && !isNaN(Number(w.dailyWage))) {
              contractWageByMonth[ym] = (contractWageByMonth[ym] || 0) + Number(w.dailyWage);
              contractWageHasAnyByMonth[ym] = true;
            }
          }
        });
      });

      Object.keys(contractHoursByMonth).forEach(ym => {
        spotLimitByMonth[ym] = Math.max(0, monthlyCap - Number(contractHoursByMonth[ym] || 0));
      });
    }

    const contractSummary = SvcContractSummary.buildContractBlocks(matched, period);
    const empTypeLabel = isFullTime ? '常勤' : (isPartTime ? '定期非常勤' : '');
    const isExistingWorker = Boolean(isFullTime || isPartTime || Object.keys(ownSlotsByDate).length > 0);
    const profile = {
      licenseNo: normLic,
      empType: empTypeLabel,
      empTypeCode: effectiveEmp,
      isFullTime,
      isPartTime,
      isExistingWorker,
      showWage: !isFullTime,
      contractBlocks: contractSummary.blocks,
      contractText: contractSummary.rawText,
      ownSlotsByDate,
      contractHoursByMonth,
      contractWageByMonth,
      contractWageHasAnyByMonth,
      spotLimitByMonth
    };

    try {
      const json = JSON.stringify(profile);
      if (json.length < 95000) cache.put(cacheKey, json, CACHE_TTL_SEC);
    } catch (e) {}

    return profile;
  }

  return Object.freeze({
    getDoctorWorkdayProfile
  });
})();