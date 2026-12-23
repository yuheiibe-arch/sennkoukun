/**
 * 役割: バックエンド「募集枠一覧」シートのスコープ別生成・除外反映・確定状態＆他エリア保護マージ・アーカイブ保存
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs,
 *                 10_Repo_Master.gs, 10_Repo_Calendar.gs, 10_Repo_Doctor.gs, 10_Repo_Entry.gs,
 *                 15_Repo_SlotExclusions.gs, 20_Domain_SlotBuilder.gs
 */
const RepoRecruitmentBoard = (() => {
  const BOARD_SHEET_NAME = '募集枠一覧';
  const COLOR_CONFIRMED_SOFT_RED = '#FCE8E6';
  const COLOR_DEFAULT_WHITE = '#FFFFFF';
  const MAX_DOCTOR_SLOTS = 6;

  function buildBoardHeaders() {
    const baseCols = [
      '枠ID', '対象期', '日付', '曜日', 'エリア', '都道府県',
      '拠点', '診療科', '開始', '終了', '時間', '日給目安', '時給目安', '仮時給'
    ];
    const docCols = [];
    for (let i = 1; i <= MAX_DOCTOR_SLOTS; i++) {
      docCols.push(`応募医師${i}`, `状態${i}`);
    }
    return baseCols.concat(docCols).concat(['枠ステータス', '確定日時', '備考']);
  }

  function isBoardRowConfirmed(row, headers, confirmedSlotIds) {
    const slotIdIdx = headers.indexOf('枠ID');
    const wStatusIdx = headers.indexOf('枠ステータス');
    const slotId = slotIdIdx >= 0 ? UtilText.cleanText(row[slotIdIdx]) : '';
    if (slotId && confirmedSlotIds.has(slotId)) return true;

    const wSt = wStatusIdx >= 0 ? UtilText.cleanText(row[wStatusIdx]) : '';
    if (wSt === '確定済' || wSt === '確定') return true;

    for (let i = 1; i <= MAX_DOCTOR_SLOTS; i++) {
      const sIdx = headers.indexOf(`状態${i}`);
      const stVal = sIdx >= 0 ? UtilText.cleanText(row[sIdx]) : '';
      if (stVal.startsWith('【確定') || stVal === '確定') return true;
    }
    return false;
  }

  function generateRecruitmentBoard(ssOpt, optionsOpt) {
    const opts = optionsOpt || {};
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const period = UtilDate.resolveTargetPeriod(
      new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]
    );
    const termLabel = `${period.fiscalYear}年度${period.term}`;

    const rawScope = UtilText.cleanText(opts.scopeArea || cfg[K.PUBLISH_SCOPE]);
    const scopeArea = (rawScope === '関西' || rawScope === '関東') ? rawScope : 'すべて';

    const baseInfo = RepoMaster.loadBases(ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(period, ss);
    const wageTable = RepoMaster.loadWageTable(period, baseInfo, ss);
    const closedRes = RepoCalendar.loadClosedDaysMap(period, baseInfo, ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(period, ss);
    const entries = RepoEntry.getAllEntries(ss);

    const excludedMap = (typeof RepoSlotExclusions !== 'undefined' && typeof RepoSlotExclusions.loadActiveExcludedMap === 'function')
      ? RepoSlotExclusions.loadActiveExcludedMap(period, baseInfo, holidayMap, ss)
      : {};

    const provRefMap = {
      '関東': Number(cfg[K.PROV_WAGE_KANTO]) || Config.RULES.PROVISIONAL_WAGE_REF['関東'],
      '関西': Number(cfg[K.PROV_WAGE_KANSAI]) || Config.RULES.PROVISIONAL_WAGE_REF['関西']
    };

    const built = SlotBuilder.buildAllSlots({
      period,
      baseInfo,
      doctorRecords: docShift.records,
      holidayMap,
      closedMap: closedRes.closedMap,
      excludedMap,
      publishScope: scopeArea,
      entries,
      provRefMap,
      wageTable,
      showOverlap: Boolean(cfg[K.SHOW_OVERLAP])
    });

    const headers = buildBoardHeaders();
    const sh = RepoSheetInit.ensureSheetWithHeaders(ss, BOARD_SHEET_NAME, headers, '#D2E3FC');

    const confirmedSlotIds = new Set();
    entries.forEach(e => {
      if (e.status === '確定' && e.ymd >= period.startYmd && e.ymd <= period.endYmd) {
        confirmedSlotIds.add(`${e.baseKey}__${e.ymd}__${e.startHour}-${e.endHour}`);
      }
    });

    const preservedRows = [];
    const preservedSlotIds = new Set();
    if (sh.getLastRow() > 1) {
      const exHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => UtilText.cleanText(h));
      const exVals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
      const termIdx = exHeaders.indexOf('対象期');
      const areaIdx = exHeaders.indexOf('エリア');
      const slotIdx = exHeaders.indexOf('枠ID');

      exVals.forEach(exRow => {
        const sId = slotIdx >= 0 ? UtilText.cleanText(exRow[slotIdx]) : '';
        if (!sId) return;
        const rTerm = termIdx >= 0 ? UtilText.cleanText(exRow[termIdx]) : '';
        if (rTerm && rTerm !== termLabel) return;

        const rArea = areaIdx >= 0 ? UtilText.cleanText(exRow[areaIdx]) : '';
        const isOtherArea = (scopeArea !== 'すべて' && rArea && rArea !== scopeArea);
        const isConfirmed = isBoardRowConfirmed(exRow, exHeaders, confirmedSlotIds);

        if (isOtherArea || isConfirmed) {
          if (preservedSlotIds.has(sId)) return;
          preservedSlotIds.add(sId);
          const mappedRow = headers.map(h => {
            const cIdx = exHeaders.indexOf(h);
            return cIdx >= 0 ? exRow[cIdx] : '';
          });
          preservedRows.push(mappedRow);
        }
      });
    }

    const newRows = [];
    built.cards.forEach(card => {
      card.options.forEach(opt => {
        const slotId = `${card.baseKey}__${card.ymd}__${opt.startHour}-${opt.endHour}`;
        if (preservedSlotIds.has(slotId)) return;

        const rowMap = {
          '枠ID': slotId,
          '対象期': termLabel,
          '日付': UtilDate.toSlashYmd(card.ymd),
          '曜日': card.dowJa,
          'エリア': card.area,
          '都道府県': card.pref,
          '拠点': card.canonical,
          '診療科': card.dept,
          '開始': opt.startHour,
          '終了': opt.endHour,
          '時間': opt.hours,
          '日給目安': opt.dailyWage !== null ? opt.dailyWage : '別途ご案内',
          '時給目安': card.minHourlyWage !== null ? `${card.minHourlyWage}〜${card.maxHourlyWage}` : '別途ご案内',
          '仮時給': Boolean(opt.isProvisional),
          '枠ステータス': '募集中',
          '確定日時': '',
          '備考': opt.isExactRemainder ? '端数空き枠' : ''
        };
        for (let i = 1; i <= MAX_DOCTOR_SLOTS; i++) {
          rowMap[`応募医師${i}`] = '';
          rowMap[`状態${i}`] = '';
        }
        newRows.push(headers.map(h => rowMap[h] !== undefined ? rowMap[h] : ''));
      });
    });

    const dateColIdx = headers.indexOf('日付');
    const areaColIdx = headers.indexOf('エリア');
    const baseColIdx = headers.indexOf('拠点');
    const startColIdx = headers.indexOf('開始');
    const collator = new Intl.Collator('ja');

    const allRows = preservedRows.concat(newRows).sort((a, b) => {
      const dA = UtilDate.toYmd(a[dateColIdx]) || '';
      const dB = UtilDate.toYmd(b[dateColIdx]) || '';
      if (dA !== dB) return dA < dB ? -1 : 1;
      const arCmp = collator.compare(String(a[areaColIdx] || ''), String(b[areaColIdx] || ''));
      if (arCmp !== 0) return arCmp;
      const bsCmp = collator.compare(String(a[baseColIdx] || ''), String(b[baseColIdx] || ''));
      if (bsCmp !== 0) return bsCmp;
      return Number(a[startColIdx] || 0) - Number(b[startColIdx] || 0);
    });

    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getMaxRows() - 1, headers.length)
        .clear({ contentsOnly: true, validationsOnly: true })
        .setBackground(COLOR_DEFAULT_WHITE);
    }
    if (allRows.length > 0) {
      sh.getRange(2, 1, allRows.length, headers.length).setValues(allRows);
      applyBoardValidationsAndColors(sh, allRows.length);
    }

    syncBoardFromEntries(ss);
    return {
      boardSheetName: BOARD_SHEET_NAME,
      period,
      scopeArea,
      slotCount: allRows.length,
      count: allRows.length,
      addedCount: newRows.length,
      preservedCount: preservedRows.length
    };
  }

  function applyBoardValidationsAndColors(sh, rowCount) {
    if (!sh || rowCount <= 0) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    const docNameCols = [];
    const stateCols = [];
    headers.forEach((h, idx) => {
      if (/^応募医師\d+$/.test(h)) docNameCols.push(idx + 1);
      if (/^状態\d+$/.test(h)) stateCols.push(idx + 1);
    });

    const bgs = Array.from({ length: rowCount }, () => Array(headers.length).fill(COLOR_DEFAULT_WHITE));
    const dataVals = sh.getRange(2, 1, rowCount, headers.length).getDisplayValues();

    dataVals.forEach((r, rIdx) => {
      let rowConfirmed = false;
      for (let k = 0; k < docNameCols.length; k++) {
        const docName = UtilText.cleanText(r[docNameCols[k] - 1]);
        const stVal = UtilText.cleanText(r[stateCols[k] - 1]);
        if (docName) {
          const choices = ['未確定', `【確定：${docName}】`, '見送り'];
          const rule = SpreadsheetApp.newDataValidation().requireValueInList(choices, true).build();
          sh.getRange(rIdx + 2, stateCols[k]).setDataValidation(rule);
        }
        if (stVal.startsWith('【確定') || stVal === '確定') {
          bgs[rIdx][docNameCols[k] - 1] = COLOR_CONFIRMED_SOFT_RED;
          bgs[rIdx][stateCols[k] - 1] = COLOR_CONFIRMED_SOFT_RED;
          rowConfirmed = true;
        }
      }
      const statusColIdx = headers.indexOf('枠ステータス');
      if (rowConfirmed || (statusColIdx >= 0 && UtilText.cleanText(r[statusColIdx]) === '確定済')) {
        if (statusColIdx >= 0) bgs[rIdx][statusColIdx] = COLOR_CONFIRMED_SOFT_RED;
      }
    });

    sh.getRange(2, 1, rowCount, headers.length).setBackgrounds(bgs);
  }

  function syncBoardFromEntries(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(BOARD_SHEET_NAME);
    if (!sh || sh.getLastRow() < 2) return;

    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    const slotIdCol = headers.indexOf('枠ID');
    const wStatusCol = headers.indexOf('枠ステータス');
    const cDateCol = headers.indexOf('確定日時');
    if (slotIdCol < 0) return;

    const activeEntries = RepoEntry.getAllEntries(ss).filter(e => e.status !== '取り下げ');
    const bySlot = {};
    activeEntries.forEach(e => {
      const k = `${e.baseKey}__${e.ymd}__${e.startHour}-${e.endHour}`;
      if (!bySlot[k]) bySlot[k] = [];
      bySlot[k].push(e);
    });

    const rowCount = sh.getLastRow() - 1;
    const vals = sh.getRange(2, 1, rowCount, headers.length).getValues();
    const nowStr = UtilDate.nowTimestamp();

    vals.forEach(row => {
      const slotId = UtilText.cleanText(row[slotIdCol]);
      const matched = bySlot[slotId] || [];

      if (matched.length === 0 && isBoardRowConfirmed(row, headers, new Set())) {
        return;
      }

      for (let i = 1; i <= MAX_DOCTOR_SLOTS; i++) {
        const dCol = headers.indexOf(`応募医師${i}`);
        const sCol = headers.indexOf(`状態${i}`);
        const item = matched[i - 1];
        if (!item) {
          if (dCol >= 0) row[dCol] = '';
          if (sCol >= 0) row[sCol] = '';
        } else {
          if (dCol >= 0) row[dCol] = item.name;
          if (sCol >= 0) {
            row[sCol] = item.status === '確定'
              ? `【確定：${item.name}】`
              : (item.status === '見送り' ? '見送り' : '未確定');
          }
        }
      }

      const anyConfirmed = matched.some(m => m.status === '確定');
      if (wStatusCol >= 0) row[wStatusCol] = anyConfirmed ? '確定済' : (matched.length > 0 ? '応募あり' : '募集中');
      if (cDateCol >= 0 && anyConfirmed && !row[cDateCol]) row[cDateCol] = nowStr;
      if (cDateCol >= 0 && !anyConfirmed) row[cDateCol] = '';
    });

    sh.getRange(2, 1, rowCount, headers.length).setValues(vals);
    applyBoardValidationsAndColors(sh, rowCount);
  }

  function archiveCurrentBoard(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(BOARD_SHEET_NAME);
    if (!sh || sh.getLastRow() < 2) throw new Error('アーカイブ対象の「募集枠一覧」が空です。');

    const ctx = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const period = UtilDate.resolveTargetPeriod(new Date(), ctx[K.TARGET_YEAR], ctx[K.TARGET_TERM], ctx[K.FORCE_OPEN]);
    const archiveName = `${period.fiscalYear}年度${period.term}先行応募`;

    const existing = ss.getSheetByName(archiveName);
    if (existing) ss.deleteSheet(existing);

    const copied = sh.copyTo(ss);
    copied.setName(archiveName);
    return { archiveName, rowCount: copied.getLastRow() - 1 };
  }

  return Object.freeze({
    BOARD_SHEET_NAME,
    generateRecruitmentBoard,
    syncBoardFromEntries,
    archiveCurrentBoard
  });
})();