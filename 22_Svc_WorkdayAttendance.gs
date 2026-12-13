/**
 * 役割: 医師情報スプレッドシート内の「常勤勤怠〇〇」「定期非常勤勤怠〇〇」から
 *       対象医師の列「1列のみ」をピンポイント高速取得し、日別シフト・振替・有給/欠勤を読み取る
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 20_Domain_NoteParser.gs
 */
const SvcWorkdayAttendance = (() => {
  const SHIFT_CELL_RE = /【([^】]+)】\s*(\d{1,2})(?:[:：](\d{2}))?\s*[～~〜\-－−ーｰ\u2010-\u2015\u2212]\s*(\d{1,2})(?:[:：](\d{2}))?/g;

  function normalizeMedId(val) {
    return String(val === null || val === undefined ? '' : val)
      .normalize('NFKC')
      .replace(/\.0+$/, '')
      .replace(/[^0-9]/g, '')
      .replace(/^0+/, '');
  }

  function parseAttendanceCell(rawText) {
    const text = String(rawText || '').trim();
    if (!text || text === '休' || text === '-') {
      return { isOff: true, isExplicitExceptionOff: false, isSubOrTransfer: false, shifts: [] };
    }

    if (/→\s*(?:欠勤|休館日)/.test(text)) {
      return { isOff: true, isExplicitExceptionOff: true, isSubOrTransfer: false, shifts: [] };
    }
    if (/→\s*(?:有給|有休)/.test(text) && !/半日有給|半休/.test(text)) {
      return { isOff: true, isExplicitExceptionOff: true, isSubOrTransfer: false, shifts: [] };
    }

    let targetPart = text;
    const isSubOrTransfer = text.includes('※振替') || text.includes('→移動依頼');

    if (text.includes('→移動依頼')) {
      targetPart = text.slice(text.indexOf('→移動依頼'));
    } else if (text.includes('契約：')) {
      const actMatch = text.match(/確定：([\s\S]*)$/);
      const contractMatch = text.match(/契約：([\s\S]*?)(?:\n確定：|$)/);
      if (actMatch && /【[^】]+】/.test(actMatch[1]) && !actMatch[1].includes('未登録')) {
        targetPart = actMatch[1];
      } else if (contractMatch) {
        targetPart = contractMatch[1];
      }
    }

    const shifts = [];
    SHIFT_CELL_RE.lastIndex = 0;
    let m;
    while ((m = SHIFT_CELL_RE.exec(targetPart)) !== null) {
      const startH = NoteParser.roundStartHour(m[2], m[3] || 0);
      const endH = NoteParser.roundEndHour(m[4], m[5] || 0);
      if (endH > startH) {
        shifts.push({
          rawBase: UtilText.cleanText(m[1]),
          startHour: startH,
          endHour: endH
        });
      }
    }

    return {
      isOff: shifts.length === 0,
      isExplicitExceptionOff: false,
      isSubOrTransfer,
      shifts
    };
  }

  /**
   * targetEmpTypesOpt: ['常勤'] または ['定期非常勤'] を渡すと該当シート1枚だけを見る（さらなる高速化）
   */
  function loadDoctorAttendanceSlots(normLic, period, baseInfo, dept, safeResolveBaseKey, rawNameByFallbackKey, ssOpt, targetEmpTypesOpt) {
    const emptyRes = {
      foundDoctorColumn: false,
      hasShiftsInPeriod: false,
      slotsByDate: {},
      subSlotsByDate: {},
      exceptionOffDates: {}
    };
    if (!normLic || !period) return emptyRes;

    try {
      const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
      const cfg = RepoSheetInit.readSettingsMap(ss);
      const url = cfg[Config.SETTING_KEYS.URL_DOCTOR_INFO];
      const { spreadsheetId } = UtilText.parseSpreadsheetUrl(url);
      if (!spreadsheetId) return emptyRes;

      const docSs = SpreadsheetApp.openById(spreadsheetId);
      const fy = String(period.fiscalYear);
      const wantFull = !targetEmpTypesOpt || targetEmpTypesOpt.includes('常勤');
      const wantPart = !targetEmpTypesOpt || targetEmpTypesOpt.includes('定期非常勤');

      const targetSheets = docSs.getSheets().filter(sh => {
        const n = String(sh.getName() || '').normalize('NFKC').replace(/\s+/g, '');
        if (!n.includes(fy)) return false;
        if (wantFull && /^常勤勤怠/.test(n)) return true;
        if (wantPart && /^定期非常勤勤怠/.test(n)) return true;
        return false;
      });

      if (targetSheets.length === 0) return emptyRes;

      const slotsByDate = {};
      const subSlotsByDate = {};
      const exceptionOffDates = {};
      let foundDoctorColumn = false;
      let hasShiftsInPeriod = false;

      targetSheets.forEach(sh => {
        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();
        if (lastRow < 4 || lastCol < 2) return;

        // ★高速化の核心：まず先頭4行（ヘッダー領域）だけを読み、医籍番号が一致する列番号を特定する
        const headRowsCount = Math.min(4, lastRow);
        const headVals = sh.getRange(1, 1, headRowsCount, lastCol).getValues();

        let calHeaderRowIdx = -1;
        let dateColIdx = 0;
        for (let r = 0; r < headRowsCount; r++) {
          const idx = headVals[r].findIndex(cell => String(cell || '').trim() === '日付');
          if (idx !== -1) {
            calHeaderRowIdx = r;
            dateColIdx = idx;
            break;
          }
        }
        if (calHeaderRowIdx === -1) return;

        const idRow = headVals[calHeaderRowIdx] || [];
        const matchCols = [];
        for (let c = dateColIdx + 1; c < idRow.length; c++) {
          if (normalizeMedId(idRow[c]) === normLic) {
            matchCols.push(c);
          }
        }
        // このシートに対象医師がいなければデータ本体は1セルも読まず即スキップ
        if (matchCols.length === 0) return;
        foundDoctorColumn = true;

        const calStartRow1Based = calHeaderRowIdx + 2; // 1-based開始行
        const numCalRows = lastRow - calStartRow1Based + 1;
        if (numCalRows <= 0) return;

        // 日付列（1列）と、一致した医師の列（通常1列）だけをピンポイント取得（通信量1/100以下）
        const dateColVals = sh.getRange(calStartRow1Based, dateColIdx + 1, numCalRows, 1).getValues();
        const docColsVals = matchCols.map(cIdx =>
          sh.getRange(calStartRow1Based, cIdx + 1, numCalRows, 1).getValues()
        );

        for (let r = 0; r < numCalRows; r++) {
          const ymd = UtilDate.toYmd(dateColVals[r][0]);
          if (!ymd) break; // カレンダー日付エリア終了（下部の集計欄に入った時点で即ループ終了）
          if (ymd < period.startYmd || ymd > period.endYmd) continue;

          docColsVals.forEach(colArr => {
            const parsed = parseAttendanceCell(colArr[r][0]);
            if (parsed.isExplicitExceptionOff) {
              exceptionOffDates[ymd] = true;
              return;
            }
            if (parsed.isOff) return;

            parsed.shifts.forEach(s => {
              const bKey = safeResolveBaseKey(s.rawBase, dept || '小児科');
              const baseObj = baseInfo.baseByKey[bKey];
              const dispName = baseObj
                ? (baseObj.canonical || baseObj.displayName || bKey)
                : (rawNameByFallbackKey[bKey] || s.rawBase || '自院');

              const slotObj = {
                baseKey: baseObj ? baseObj.baseKey : bKey,
                displayName: dispName,
                startHour: s.startHour,
                endHour: s.endHour,
                startMin: s.startHour * 60,
                endMin: s.endHour * 60
              };

              if (!slotsByDate[ymd]) slotsByDate[ymd] = [];
              const dup = slotsByDate[ymd].some(ex =>
                ex.baseKey === slotObj.baseKey && ex.startHour === slotObj.startHour && ex.endHour === slotObj.endHour
              );
              if (!dup) {
                slotsByDate[ymd].push(slotObj);
                hasShiftsInPeriod = true;
              }

              if (parsed.isSubOrTransfer) {
                if (!subSlotsByDate[ymd]) subSlotsByDate[ymd] = [];
                subSlotsByDate[ymd].push(slotObj);
              }
            });
          });
        }
      });

      return {
        foundDoctorColumn,
        hasShiftsInPeriod,
        slotsByDate,
        subSlotsByDate,
        exceptionOffDates
      };
    } catch (e) {
      return emptyRes;
    }
  }

  return Object.freeze({
    loadDoctorAttendanceSlots
  });
})();