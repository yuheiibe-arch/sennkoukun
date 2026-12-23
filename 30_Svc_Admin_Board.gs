/**
 * 役割: 管理者画面向けの日別シフト配置構築（1診・2診・エリア別データソース対応）および医師別統計・月間平均算出
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_*.gs, 20_Domain_NoteParser.gs, 30_Svc_Slots.gs
 */
const SvcAdminBoard = (() => {
  const BOARD_STATIC_CACHE_PREFIX = 'ADMIN_BOARD_STATIC_V2_';
  const BOARD_STATIC_TTL_SEC = 600;

  function getStaticContextCached(ctx) {
    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ctx.ss);
    const sig = `${(UtilText.parseSpreadsheetUrl(urls.kantoUrl).spreadsheetId || '').slice(0, 6)}_${(UtilText.parseSpreadsheetUrl(urls.kansaiUrl).spreadsheetId || '').slice(0, 6)}`;
    const cacheKey = `${BOARD_STATIC_CACHE_PREFIX}${ctx.period.matrixSheetName}_${sig}`;
    const cache = CacheService.getScriptCache();

    try {
      const raw = cache.get(cacheKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.bases) && Array.isArray(parsed.parsedDoctors)) {
          return parsed;
        }
      }
    } catch (e) {}

    const baseInfo = RepoMaster.loadBases(ctx.ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(ctx.period, ctx.ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(ctx.period, ctx.ss);

    const parsedDoctors = (docShift.records || []).map(rec => {
      const { blocks } = NoteParser.parseDoctorRecord(rec, baseInfo.resolveBaseKey, baseInfo.baseByKey);
      return {
        name: rec.name,
        empType: rec.empType,
        blocks
      };
    });

    const staticObj = {
      bases: baseInfo.bases || [],
      holidayMap: holidayMap || {},
      parsedDoctors
    };

    try {
      const json = JSON.stringify(staticObj);
      if (json.length < 95000) {
        cache.put(cacheKey, json, BOARD_STATIC_TTL_SEC);
      }
    } catch (e) {}

    return staticObj;
  }

  function buildDayTimetable(ymd, period, baseInfo, doctorRecords, holidayMap, entries) {
    const dm = UtilDate.getDayMeta(ymd);
    if (!dm) return [];
    const isHol = Boolean(holidayMap && holidayMap[ymd]);
    const dayEntries = (entries || []).filter(e => e.ymd === ymd && e.status !== '取り下げ');

    const occByBase = {};
    (baseInfo.bases || []).forEach(b => {
      occByBase[b.baseKey] = { slot1: [], slot2: [] };
    });

    const doctorList = (doctorRecords && doctorRecords.length > 0 && doctorRecords[0].blocks)
      ? doctorRecords
      : (doctorRecords || []).map(rec => {
          const { blocks } = NoteParser.parseDoctorRecord(rec, baseInfo.resolveBaseKey, baseInfo.baseByKey);
          return { name: rec.name, empType: rec.empType, blocks };
        });

    doctorList.forEach(rec => {
      (rec.blocks || []).forEach(blk => {
        if (ymd < blk.startYmd || ymd > blk.endYmd) return;
        if (blk.joinDate && ymd < blk.joinDate) return;
        if (blk.leaveDate && ymd > blk.leaveDate) return;
        if (dm.isYearEnd && !blk.yearEndWork) return;
        if (isHol && !blk.holidayWork) return;

        (blk.shifts || []).forEach(sh => {
          if (!sh.dows.includes(dm.dow) || !sh.weeks.includes(dm.nthWeek)) return;
          const target = occByBase[sh.baseKey];
          if (!target) return;
          const seg = {
            doctorName: rec.name,
            empType: rec.empType,
            startHour: sh.startHour,
            endHour: sh.endHour
          };
          const overlaps1 = target.slot1.some(x => UtilDate.hasHourOverlap(x.startHour, x.endHour, sh.startHour, sh.endHour));
          if (!overlaps1) target.slot1.push(seg);
          else target.slot2.push(seg);
        });
      });
    });

    return (baseInfo.bases || [])
      .filter(b => (!b.openDate || ymd >= b.openDate))
      .map(b => {
        const occ = occByBase[b.baseKey] || { slot1: [], slot2: [] };
        const apps = dayEntries
          .filter(e => e.baseKey === b.baseKey)
          .map(e => ({
            entryId: e.entryId,
            submittedAt: e.submittedAt,
            confirmedAt: e.status === '確定' ? (e.mailAt || e.submittedAt) : '',
            licenseNo: e.licenseNo,
            doctorName: e.name,
            email: e.email,
            startHour: e.startHour,
            endHour: e.endHour,
            hours: e.hours,
            dailyWage: e.dailyWage,
            status: e.status,
            hasOverlap: e.hasOverlap,
            mailStatus: e.mailStatus,
            staffName: e.staffName || ''
          }));

        return {
          baseKey: b.baseKey,
          canonical: b.canonical,
          displayName: b.displayName,
          dept: b.dept,
          area: b.area,
          pref: b.pref,
          closeHour: b.closeHour,
          slot1: occ.slot1,
          slot2: occ.slot2,
          applications: apps
        };
      });
  }

  function getDayTimetableOnly(ymdOpt) {
    const ctx = SvcSlots.getCurrentContext();
    const ymd = UtilDate.toYmd(ymdOpt) || ctx.period.startYmd;
    const stCtx = getStaticContextCached(ctx);
    const dayEntries = RepoEntry.getAllEntries(ctx.ss).filter(e => e.ymd === ymd && e.status !== '取り下げ');
    const timetable = buildDayTimetable(
      ymd, ctx.period, { bases: stCtx.bases }, stCtx.parsedDoctors, stCtx.holidayMap, dayEntries
    );
    return { ymd, timetable };
  }

  function computeDoctorStatistics(entries, invitedDoctors, period) {
    const monthCount = Math.max(1, (period && period.months && period.months.length) || 6);
    const statsMap = {};

    (invitedDoctors || []).forEach(d => {
      statsMap[d.licenseNo] = {
        licenseNo: d.licenseNo,
        name: d.name,
        area: d.area,
        dept: d.dept,
        appliedHours: 0,
        confirmedHours: 0,
        rejectedHours: 0,
        withdrawnHours: 0,
        appliedCount: 0,
        confirmedCount: 0
      };
    });

    (entries || []).forEach(e => {
      if (period && (e.ymd < period.startYmd || e.ymd > period.endYmd)) return;
      if (!statsMap[e.licenseNo]) {
        statsMap[e.licenseNo] = {
          licenseNo: e.licenseNo,
          name: e.name,
          area: e.area,
          dept: e.dept,
          appliedHours: 0,
          confirmedHours: 0,
          rejectedHours: 0,
          withdrawnHours: 0,
          appliedCount: 0,
          confirmedCount: 0
        };
      }
      const st = statsMap[e.licenseNo];
      const h = Number(e.hours || 0);
      if (e.status === '取り下げ') {
        st.withdrawnHours += h;
        return;
      }
      st.appliedHours += h;
      st.appliedCount++;
      if (e.status === '確定') {
        st.confirmedHours += h;
        st.confirmedCount++;
      } else if (e.status === '見送り') {
        st.rejectedHours += h;
      }
    });

    const rows = Object.values(statsMap).map(r => ({
      ...r,
      appliedMonthlyAvg: Number((r.appliedHours / monthCount).toFixed(1)),
      confirmedMonthlyAvg: Number((r.confirmedHours / monthCount).toFixed(1)),
      adoptionRatePct: r.appliedHours > 0 ? Math.round((r.confirmedHours / r.appliedHours) * 100) : 0
    }));

    rows.sort((a, b) => b.confirmedHours - a.confirmedHours || b.appliedHours - a.appliedHours);

    const totalAppliedHours = rows.reduce((s, r) => s + r.appliedHours, 0);
    const totalConfirmedHours = rows.reduce((s, r) => s + r.confirmedHours, 0);
    const activeDoctorCount = rows.filter(r => r.appliedHours > 0).length;

    return {
      monthCount,
      summary: {
        totalAppliedHours,
        totalConfirmedHours,
        activeDoctorCount,
        avgAppliedPerDoctor: activeDoctorCount > 0 ? Number((totalAppliedHours / activeDoctorCount).toFixed(1)) : 0,
        avgConfirmedPerDoctor: activeDoctorCount > 0 ? Number((totalConfirmedHours / activeDoctorCount).toFixed(1)) : 0,
        monthlyAvgConfirmedAll: Number((totalConfirmedHours / monthCount).toFixed(1))
      },
      doctors: rows
    };
  }

  return Object.freeze({
    buildDayTimetable,
    getDayTimetableOnly,
    computeDoctorStatistics
  });
})();