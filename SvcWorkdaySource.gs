/**
 * 役割: 医師情報スプレッドシートの動的シート特定、契約/勤怠の照会、案内時点常勤判定
 */
const SvcWorkdaySource = (() => {
  const DOCTOR_INFO_SPREADSHEET_ID = '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA';

  function normalizeMedId(val) {
    const s = SvcWorkdayParser.toHalfWidth(val).replace(/[^0-9]/g, '').trim();
    if (!s) return '';
    return /^\d+$/.test(s) ? String(parseInt(s, 10)) : s;
  }

  function findDynamicSheets(ss, yearStr) {
    const sheets = ss.getSheets();
    const isExcluded = (name) => /紹介会社|調整リスト|退避/.test(name);
    const out = {
      fullTimeContract: [],
      partTimeContract: [],
      fullTimeAttendance: [],
      partTimeAttendance: []
    };

    sheets.forEach(sh => {
      const name = String(sh.getName() || '').trim();
      if (isExcluded(name)) return;
      const hasYear = name.indexOf(yearStr) !== -1;
      const isAttendance = /勤怠|出勤|シフト/.test(name);
      const isPartTime = name.indexOf('定期非常勤') !== -1;
      const isFullTime = !isPartTime && name.indexOf('常勤') !== -1;

      if (isPartTime && isAttendance && hasYear) out.partTimeAttendance.push(sh);
      else if (isFullTime && isAttendance && hasYear) out.fullTimeAttendance.push(sh);
      else if (isPartTime && !isAttendance && hasYear) out.partTimeContract.push(sh);
      else if (isFullTime && !isAttendance && hasYear) out.fullTimeContract.push(sh);
    });

    return out;
  }

  function evaluateFullTimeAtOffer(entryDate, retireDate, offerRefDate) {
    const refDt = SvcWorkdayParser.stripTime(offerRefDate) || SvcWorkdayParser.stripTime(new Date());
    if (entryDate && refDt < entryDate) return false;
    if (retireDate && refDt > retireDate) return false;
    return true;
  }

  function buildHolidaySet(yearStr, holidayMapOpt) {
    const set = new Set();
    if (holidayMapOpt && typeof holidayMapOpt === 'object') {
      Object.keys(holidayMapOpt).forEach(k => set.add(String(k).replace(/\//g, '-')));
    }
    try {
      const activeSs = SpreadsheetApp.getActiveSpreadsheet();
      const holSheet = activeSs.getSheetByName('祝日');
      if (holSheet) {
        const vals = holSheet.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const dt = SvcWorkdayParser.parseFlexibleDate(vals[i][0], yearStr);
          const ymd = SvcWorkdayParser.formatYmd(dt);
          if (ymd) set.add(ymd);
        }
      }
    } catch (e) {}
    return set;
  }

  function collectFromContractSheets(sheets, lic, yr, holidaySet, ownSlotsByDate, onFullTimeMatch) {
    sheets.forEach(sh => {
      const values = sh.getDataRange().getValues();
      if (!values || values.length < 2) return;
      const headers = values[0].map(h => String(h || '').trim());
      const licCol = headers.findIndex(h => h.indexOf('医籍') !== -1);
      const noteCol = headers.findIndex(h => h.indexOf('勤務備考') !== -1);
      const entryCol = headers.findIndex(h => h.indexOf('入職日') !== -1);
      const retireCol = headers.findIndex(h => h.indexOf('退職日') !== -1);

      for (let r = 1; r < values.length; r++) {
        const row = values[r];
        if (licCol >= 0 && normalizeMedId(row[licCol]) === lic) {
          if (typeof onFullTimeMatch === 'function') {
            const entryDt = entryCol >= 0 ? SvcWorkdayParser.parseFlexibleDate(row[entryCol], yr) : null;
            const retireDt = retireCol >= 0 ? SvcWorkdayParser.parseFlexibleDate(row[retireCol], yr) : null;
            onFullTimeMatch(entryDt, retireDt);
          }
          const noteText = noteCol >= 0 ? String(row[noteCol] || '') : '';
          const blocks = SvcWorkdayParser.parseRemarksToBlocks(noteText, yr);
          SvcWorkdayParser.expandSlotsByDate(blocks, holidaySet, ownSlotsByDate);
        }
      }
    });
  }

  function collectFromAttendanceSheets(sheets, lic, yr, ownSlotsByDate) {
    sheets.forEach(sh => {
      const values = sh.getDataRange().getValues();
      if (!values || values.length < 2) return;
      const headers = values[0].map(h => String(h || '').trim());
      const licCol = headers.findIndex(h => h.indexOf('医籍') !== -1);
      const dateCol = headers.findIndex(h => /日付|勤務日|対象日|年月日/.test(h));
      const shiftCol = headers.findIndex(h => /勤務|シフト|実績/.test(h) && !/備考|時間/.test(h));

      for (let r = 1; r < values.length; r++) {
        const row = values[r];
        if (licCol >= 0 && normalizeMedId(row[licCol]) === lic) {
          const shiftMark = shiftCol >= 0 ? String(row[shiftCol] || '').trim() : '';
          if (dateCol >= 0 && (!shiftMark || !/休|欠勤|有給/.test(shiftMark))) {
            const dt = SvcWorkdayParser.parseFlexibleDate(row[dateCol], yr);
            const ymd = SvcWorkdayParser.formatYmd(dt);
            if (ymd) {
              const tr = SvcWorkdayParser.parseTimeRangeMinutes(shiftMark);
              if (!ownSlotsByDate[ymd]) ownSlotsByDate[ymd] = [];
              ownSlotsByDate[ymd].push({
                startMin: tr ? tr.startMin : 0,
                endMin: tr ? tr.endMin : 24 * 60
              });
            }
          }
        }
      }
    });
  }

  function loadDoctorProfile(licenseNo, yearStr, offerRefDate, holidayMapOpt) {
    const lic = normalizeMedId(licenseNo);
    const yr = SvcWorkdayParser.toHalfWidth(yearStr || '2026').replace(/[^0-9]/g, '') || '2026';
    const holidaySet = buildHolidaySet(yr, holidayMapOpt);
    const ownSlotsByDate = {};
    let isActiveFullTime = false;

    const ss = SpreadsheetApp.openById(DOCTOR_INFO_SPREADSHEET_ID);
    const dyn = findDynamicSheets(ss, yr);

    collectFromContractSheets(dyn.fullTimeContract, lic, yr, holidaySet, ownSlotsByDate, (entryDt, retireDt) => {
      if (evaluateFullTimeAtOffer(entryDt, retireDt, offerRefDate)) {
        isActiveFullTime = true;
      }
    });

    collectFromContractSheets(dyn.partTimeContract, lic, yr, holidaySet, ownSlotsByDate, null);
    collectFromAttendanceSheets(dyn.fullTimeAttendance.concat(dyn.partTimeAttendance), lic, yr, ownSlotsByDate);

    return {
      licenseNo: lic,
      isActiveFullTime,
      showWage: !isActiveFullTime,
      ownSlotsByDate
    };
  }

  return {
    loadDoctorProfile
  };
})();