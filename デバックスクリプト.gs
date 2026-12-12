/**
 * 【削除用・テスト専用ファイル】
 * 役割: 環境未準備状態からの一発セットアップ、2026年度下期テスト切替、募集枠一覧生成、ダミー応募〜確定〜キャンセル検証、テスト後クリーンアップ
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_SheetInit.gs, 10_Repo_Entry.gs, 10_Repo_RecruitmentBoard.gs, 30_Svc_Slots.gs
 * ※本番運用開始・不要になった際は本ファイル（99_DebugTools.gs）をそのまま削除してください。
 */
const DebugTools = (() => {
  const TEST_TAG = 'DEBUG_TEST_2026H2';

  /** 1. 初期セットアップ＋2026年度下期テスト設定＋募集枠一覧生成を一括実行する */
  function runFullBootstrap2026H2() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    RepoSheetInit.setupAllSheets();

    const setSh = ss.getSheetByName(Config.SHEETS.SETTINGS);
    const rows = setSh.getRange(2, 1, setSh.getLastRow() - 1, 2).getValues();
    rows.forEach(([k, v], idx) => {
      if (k === Config.SETTING_KEYS.TARGET_YEAR) setSh.getRange(idx + 2, 2).setValue(2026);
      if (k === Config.SETTING_KEYS.TARGET_TERM) setSh.getRange(idx + 2, 2).setValue('下期');
      if (k === Config.SETTING_KEYS.FORCE_OPEN) setSh.getRange(idx + 2, 2).setValue(true);
    });

    SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: false });
    const boardRes = RepoRecruitmentBoard.generateRecruitmentBoard(ss);
    console.log('2026年度下期セットアップ完了:', JSON.stringify(boardRes));
    return boardRes;
  }

  /** 2. ダミー応募→【確定：〇〇】（薄い赤着色）→キャンセル復帰の一連をテストする */
  function testBoardAssignConfirmAndCancel() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const boardSh = ss.getSheetByName(RepoRecruitmentBoard.BOARD_SHEET_NAME);
    if (!boardSh || boardSh.getLastRow() < 2) {
      throw new Error('先に debug_bootstrap2026H2() を実行して募集枠一覧を作成してください。');
    }

    const sampleRow = boardSh.getRange(2, 1, 1, 10).getDisplayValues()[0];
    const ymd = UtilDate.toYmd(sampleRow[2]);
    const dm = UtilDate.getDayMeta(ymd);
    const baseName = sampleRow[6];
    const dept = sampleRow[7];
    const startH = Number(sampleRow[8]);
    const endH = Number(sampleRow[9]);
    const hours = Number(sampleRow[10]);

    const testEntry = [{
      entryId: `${TEST_TAG}-001`,
      receiptId: TEST_TAG,
      submittedAt: UtilDate.nowTimestamp(),
      licenseNo: '999999',
      name: 'テスト医師',
      email: 'debug-test@example.com',
      area: sampleRow[4],
      base: baseName,
      dept,
      baseKey: `${baseName}__${dept}`,
      ymd,
      ym: ymd.slice(0, 7),
      dowJa: dm.dowJa,
      startHour: startH,
      endHour: endH,
      hours,
      dailyWage: 40000,
      wageDetail: 'テスト算出',
      isProvisional: false,
      status: '確定',
      hasOverlap: false,
      monthlyConfirmedHours: hours,
      mailStatus: '未送信',
      mailAt: '',
      draftId: '',
      staffName: ''
    }];

    RepoEntry.appendEntries(testEntry, ss);
    RepoRecruitmentBoard.syncBoardFromEntries(ss);
    console.log('確定反映テスト完了（薄い赤着色を確認してください）:', baseName, ymd);
    return { baseName, ymd };
  }

  /** 3. テスト用ダミーデータ（DEBUG_TEST_2026H2）を削除して元の状態に戻す */
  function cleanupTestEntries() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const all = RepoEntry.getAllEntries(ss).filter(e => e.receiptId !== TEST_TAG);
    RepoEntry.writeEntriesAll(all, ss);
    RepoRecruitmentBoard.syncBoardFromEntries(ss);
    console.log('テストデータ削除・色復帰完了');
  }

  return Object.freeze({
    runFullBootstrap2026H2,
    testBoardAssignConfirmAndCancel,
    cleanupTestEntries
  });
})();

/** エディタから直接実行できるデバッグ入口関数（不要時はファイルごと削除） */
function debug_bootstrap2026H2() {
  return DebugTools.runFullBootstrap2026H2();
}

function debug_testConfirmAndRed() {
  return DebugTools.testBoardAssignConfirmAndCancel();
}

function debug_cleanupTest() {
  return DebugTools.cleanupTestEntries();
}