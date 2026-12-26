/**
 * 役割: 「招待医師」シートの正規化純粋関数と、「所属（紹介会社）」「雇用形態（常勤／定非／スポット）」列の整備・入力規則設定
 * 依存: 00_Config.gs, 01_Util_Text.gs
 */
const RepoDoctorEmpTypeSchema = (() => {
  const EMP_TYPES = Object.freeze(['常勤', '定非', 'スポット']);
  const AGENCY_LIST = Object.freeze(['エムスリー', '民間医局']);

  function normalizeLic(val) {
    return String(val === null || val === undefined ? '' : val)
      .normalize('NFKC')
      .replace(/\.0+$/, '')
      .replace(/[^0-9]/g, '')
      .replace(/^0+/, '');
  }

  function normalizePersonName(val) {
    return UtilText.normalizeKey(val).replace(/(先生|医師|ドクター|Dr\.?)$/i, '');
  }

  function normalizeAgency(rawVal) {
    const s = UtilText.cleanText(rawVal);
    if (!s) return '';
    if (/エムスリー|m3/i.test(s)) return 'エムスリー';
    if (/民間医局|メディカル・?プリンシプル|medical[\s\-]*principle/i.test(s)) return '民間医局';
    return '';
  }

  function normalizeEmpType(rawVal) {
    const s = UtilText.cleanText(rawVal);
    if (!s) return '';
    if (s.includes('常勤') && !s.includes('非常勤')) return '常勤';
    if (s === '定非' || s.includes('定期非常勤')) return '定非';
    if (s === 'スポット' || s === '非常勤' || s.includes('スポット')) return 'スポット';
    return '';
  }

  function isFullTimeEmpType(empType) {
    return normalizeEmpType(empType) === '常勤';
  }

  function getHeaderMap(sheet) {
    if (!sheet || sheet.getLastColumn() === 0) return {};
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    const map = {};
    headers.forEach((h, i) => {
      const k = UtilText.cleanText(h);
      if (k && map[k] === undefined) map[k] = i;
    });
    return map;
  }

  function applyColumnValidations(sheet, colMap) {
    if (!sheet) return;
    const col = colMap || getHeaderMap(sheet);
    const maxR = Math.max(100, sheet.getMaxRows() - 1);
    if (col['所属'] !== undefined) {
      const agencyRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(AGENCY_LIST, true)
        .setAllowInvalid(true)
        .build();
      sheet.getRange(2, col['所属'] + 1, maxR, 1).setDataValidation(agencyRule);
    }
    if (col['雇用形態'] !== undefined) {
      const empRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(EMP_TYPES, true)
        .setAllowInvalid(false)
        .build();
      sheet.getRange(2, col['雇用形態'] + 1, maxR, 1).setDataValidation(empRule);
    }
  }

  /** 「所属」と「雇用形態」を厳格分離し、旧「所属元」列や誤入力された雇用形態値を自動移行する */
  function ensureInvitedSheetColumns(sheet) {
    if (!sheet) return {};
    const reqHeaders = Config.LOCAL_HEADERS.INVITED;
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, reqHeaders.length)
        .setValues([reqHeaders])
        .setFontWeight('bold')
        .setBackground('#E8F0FE');
      sheet.setFrozenRows(1);
      const initCol = getHeaderMap(sheet);
      applyColumnValidations(sheet, initCol);
      return initCol;
    }

    let col = getHeaderMap(sheet);

    if (col['所属'] === undefined && col['所属元'] !== undefined) {
      sheet.getRange(1, col['所属元'] + 1).setValue('所属');
      col = getHeaderMap(sheet);
    }

    if (col['所属'] !== undefined && col['所属元'] !== undefined && col['雇用形態'] === undefined) {
      const dataRows = sheet.getLastRow() - 1;
      if (dataRows > 0) {
        const shozokuVals = sheet.getRange(2, col['所属'] + 1, dataRows, 1).getValues();
        const motoVals = sheet.getRange(2, col['所属元'] + 1, dataRows, 1).getValues();
        let touched = false;
        for (let i = 0; i < dataRows; i++) {
          const agInMoto = normalizeAgency(motoVals[i][0]);
          if (agInMoto && !normalizeAgency(shozokuVals[i][0])) {
            shozokuVals[i][0] = agInMoto;
            motoVals[i][0] = '';
            touched = true;
          }
        }
        if (touched) {
          sheet.getRange(2, col['所属'] + 1, dataRows, 1).setValues(shozokuVals);
          sheet.getRange(2, col['所属元'] + 1, dataRows, 1).setValues(motoVals);
        }
      }
      sheet.getRange(1, col['所属元'] + 1).setValue('雇用形態');
      col = getHeaderMap(sheet);
    }

    const missing = reqHeaders.filter(h => col[h] === undefined);
    if (missing.length > 0) {
      const startCol1 = sheet.getLastColumn() + 1;
      sheet.getRange(1, startCol1, 1, missing.length)
        .setValues([missing])
        .setFontWeight('bold')
        .setBackground('#E8F0FE');
      col = getHeaderMap(sheet);
    }

    const numRows = sheet.getLastRow() - 1;
    if (numRows > 0 && col['所属'] !== undefined && col['雇用形態'] !== undefined) {
      const shozokuRange = sheet.getRange(2, col['所属'] + 1, numRows, 1);
      const empRange = sheet.getRange(2, col['雇用形態'] + 1, numRows, 1);
      const sVals = shozokuRange.getValues();
      const eVals = empRange.getValues();
      let migrated = false;

      for (let i = 0; i < numRows; i++) {
        const leakedEmp = normalizeEmpType(sVals[i][0]);
        if (leakedEmp) {
          if (!normalizeEmpType(eVals[i][0])) eVals[i][0] = leakedEmp;
          sVals[i][0] = '';
          migrated = true;
        }
      }
      if (migrated) {
        empRange.setValues(eVals);
        shozokuRange.clearDataValidations();
        shozokuRange.setValues(sVals);
        applyColumnValidations(sheet, col);
      }
    }

    return col;
  }

  return Object.freeze({
    EMP_TYPES,
    AGENCY_LIST,
    normalizeLic,
    normalizePersonName,
    normalizeAgency,
    normalizeEmpType,
    isFullTimeEmpType,
    ensureInvitedSheetColumns,
    applyColumnValidations
  });
})();