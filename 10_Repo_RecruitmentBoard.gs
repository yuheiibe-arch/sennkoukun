/**
 * 役割: バックエンド「募集枠一覧」シートの生成・応募反映・確定時(【確定：〇〇】)の薄い赤着色・キャンセル復帰・アーカイブ保存
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 10_Repo_Master.gs, 10_Repo_Calendar.gs, 10_Repo_Doctor.gs, 10_Repo_Entry.gs, 20_Domain_SlotBuilder.gs
 */
const RepoRecruitmentBoard = (() => {
  const BOARD_SHEET_NAME = '募集枠一覧';
  const COLOR_CONFIRMED_SOFT_RED = '#FCE8E6';
  const COLOR_DEFAULT_WHITE = '#FFFFFF';
  const MAX_DOCTOR_SLOTS = 6; // 1枠あたりに持たせる医師独立列の最大組数（応募医師N / 状態N）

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

  /**
   * 対象期間（例: 2026年度下期 10/1〜3/31）の1診目空き枠から「募集枠一覧」シートを生成・更新する
   */
  function generateRecruitmentBoard(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const K = Config.SETTING_KEYS;
    const period = UtilDate.resolveTargetPeriod(
      new Date(), cfg[K.TARGET_YEAR], cfg[K.TARGET_TERM], cfg[K.FORCE_OPEN]
    );

    const baseInfo = RepoMaster.loadBases(ss);
    const { map: holidayMap } = RepoCalendar.getHolidayMap(period, ss);
    const wageTable = RepoMaster.loadWageTable(period, baseInfo, ss);
    const closedRes = RepoCalendar.loadClosedDaysMap(period, baseInfo, ss);
    const docShift = RepoDoctor.loadDoctorShiftRecords(period, ss);
    const entries = RepoEntry.getAllEntries(ss);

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
      entries,
      provRefMap,
      wageTable,
      showOverlap: Boolean(cfg[K.SHOW_OVERLAP])
    });

    const sh = RepoSheetInit.ensureSheetWithHeaders(ss, BOARD_SHEET_NAME, buildBoardHeaders(), '#D2E3FC');
    const headers = buildBoardHeaders();
    const rows = [];

    built.cards.forEach(card => {
      card.options.forEach(opt => {
        const slotId = `${card.baseKey}__${card.ymd}__${opt.startHour}-${opt.endHour}`;
        const rowMap = {
          '枠ID': slotId,
          '対象期': `${period.fiscalYear}年度${period.term}`,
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
        rows.push(headers.map(h => rowMap[h] !== undefined ? rowMap[h] : ''));
      });
    });

    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getMaxRows() - 1, headers.length).clearContent().setBackground(COLOR_DEFAULT_WHITE);
    }
    if (rows.length > 0) {
      sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
      applyBoardValidationsAndColors(sh, rows.length);
    }

    // 既存の希望集約データがあれば最新状態で反映
    syncBoardFromEntries(ss);
    return { boardSheetName: BOARD_SHEET_NAME, period, slotCount: rows.length };
  }

  /** 各医師の状態列にプルダウンを設定し、【確定：〇〇】の薄い赤着色を適用する */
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
      if (rowConfirmed) {
        const statusColIdx = headers.indexOf('枠ステータス');
        if (statusColIdx >= 0) bgs[rIdx][statusColIdx] = COLOR_CONFIRMED_SOFT_RED;
      }
    });

    sh.getRange(2, 1, rowCount, headers.length).setBackgrounds(bgs);
  }

  /**
   * 希望集約シートの最新状態（応募・確定・見送り・キャンセル/取り下げ）を「募集枠一覧」の独立列へ同期する
   * ・キャンセル（取り下げ）された枠は空欄に戻し、薄い赤着色も元に戻す
   */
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
            row[sCol] = item.status === '確定' ? `【確定：${item.name}】` : '未確定';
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

  /** 現在の募集枠一覧を「2026年度下期先行応募」等のアーカイブシートへ複製保存する */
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