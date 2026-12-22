/**
 * 役割: スプレッドシートのカスタムメニュー・トリガー・管理者ワークベンチおよびメール確認ダイアログの接続
 * 依存するファイル: 00_Config.gs, 10_Repo_*.gs, 15_Repo_SlotExclusions.gs, 30_Svc_Slots.gs,
 *                 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin.gs, 30_Svc_Admin_Board.gs,
 *                 30_Svc_NewYearPrep.gs, 31_Svc_SlotPublish.gs, 41_AdminWeb.gs
 */

const ADMIN_TEST_MAIL = 'yuhei.ibe@mnys.jp';
const DOCTOR_MASTER_SPREADSHEET_ID = '1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc';

function includeHtml(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('先行応募管理')
    .addItem('0. 🌐 管理者ワークベンチをWeb全画面で開く', 'menu_openAdminWebUrl')
    .addSeparator()
    .addItem('1. 初期セットアップ（全シート自動生成＆拠点同期）', 'menu_setupSheets')
    .addItem('2. 拠点アクセス同期・外部マスタ接続テスト', 'menu_syncAccessWithDiag')
    .addItem('3. 新年度準備（医師情報取得・祝日更新・アーカイブ・枠再生成）', 'menu_prepareNewYear2027H1')
    .addToUi();
}

function menu_openAdminWebUrl() {
  AdminWeb.showUrlLauncherDialog();
}

function menu_prepareNewYear2027H1() {
  const ui = SpreadsheetApp.getUi();
  const ref = SvcNewYearPrep.inspectReferenceDoctors(2027);
  const msg = [
    '【参考とする医師情報データ】',
    `対象シート: ${ref.sheetNames.join(', ') || 'なし'}`,
    `対象医師数: ${ref.doctorCount} 名`,
    ref.patternSamples.length > 0 ? `勤務備考サンプル:\n- ${ref.patternSamples.join('\n- ')}` : '',
    '',
    '公開範囲の祝日取得、過去応募のアーカイブ、募集枠の上書き再生成を実行しますか？'
  ].filter(Boolean).join('\n');

  const ans = ui.alert('新年度準備（2027年度上期）の確認', msg, ui.ButtonSet.OK_CANCEL);
  if (ans !== ui.Button.OK) return;

  const res = SvcNewYearPrep.runNewYearPreparation(2027, '上期');
  ui.alert(
    '新年度準備完了',
    [
      `対象期間: ${res.periodLabel}`,
      `取得祝日件数: ${res.holidayCount} 件${res.holidayWarning ? '（' + res.holidayWarning + '）' : ''}`,
      `アーカイブ退避: ${res.archiveRes.sheetName}（${res.archiveRes.movedCount} 件）`,
      `募集枠一覧再生成: ${res.boardCount} 件`
    ].join('\n'),
    ui.ButtonSet.OK
  );
}

/**
 * シンプル・トリガー（openById等の制限APIは呼ばず、自シートのステータス変更のみ処理）
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const sh = e.range.getSheet();
  if (sh.getName() !== Config.SHEETS.ENTRIES || e.range.getRow() < 2) return;

  const colMap = RepoEntry.getHeaderIndexMap(sh);
  if (e.range.getColumn() !== (colMap['ステータス'] + 1)) return;

  const res = SvcTransfer.recalculateAndOptionallySort(false);
  if (typeof RepoRecruitmentBoard !== 'undefined') {
    RepoRecruitmentBoard.syncBoardFromEntries(SpreadsheetApp.getActiveSpreadsheet());
  }
  if (res.overLimitAlerts.length > 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast(res.overLimitAlerts.join('\n'), '月間80時間 超過通知', 10);
  }
}

/**
 * インストール型トリガー（イベントの種類: 編集時）から呼び出すハンドラ
 */
function installed_onEdit(e) {
  if (!e || !e.range) return;
  try {
    _enrichInvitedSheetOnEdit(e);
  } catch (err) {
    console.error('installed_onEdit error:', err);
  }
}

function menu_setupSheets() {
  const ui = SpreadsheetApp.getUi();
  const { period, syncRes } = RepoSheetInit.setupAllSheets();
  const syncMsg = syncRes.ok
    ? `拠点アクセス同期: 全${syncRes.total}拠点（新規 ${syncRes.addedCount}件 / 登録反映 ${syncRes.urlUpdatedCount}件）`
    : `拠点アクセス同期: ${syncRes.message}`;
  ui.alert('初期セットアップ完了', `全シートおよび確認表(${period.matrixSheetName})を準備しました。\n対象期間: ${period.periodLabel}\n${syncMsg}`, ui.ButtonSet.OK);
}

function menu_syncAccessWithDiag() {
  const ui = SpreadsheetApp.getUi();
  const diag = RepoSheetInit.diagnoseExternalMasters();
  const res = RepoSheetInit.syncAccessSheetFromMasters();
  if (!res.ok) {
    ui.alert('同期エラー', `${res.message}\n\n${diag.lines.join('\n')}`, ui.ButtonSet.OK);
    return;
  }
  ui.alert(
    '拠点アクセス同期完了',
    `全 ${res.total} 拠点を同期しました（新規 ${res.addedCount}件 / 登録反映 ${res.urlUpdatedCount}件）\n\n【接続診断】\n${diag.lines.join('\n')}`,
    ui.ButtonSet.OK
  );
}

function dlg_getMailTargets(staffName) { return SvcMail.getPendingMailTargets(staffName); }
function dlg_createDrafts(staffName)   { return SvcMail.createDraftsViaCaps(staffName); }
function dlg_sendDrafts(staffName)     { return SvcMail.sendApprovedDraftsViaCaps(staffName); }

function admin_getDashboardMeta(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return AdminWeb.getDashboardMeta();
}
function admin_getConfirmHistoryByPeriod(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcNewYearPrep.loadConfirmSheetHistoryByPeriod();
}
function admin_getWorkbenchPayload(ymd, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.getWorkbenchPayload(ymd);
}
function admin_getDayTimetable(ymd, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdminBoard.getDayTimetableOnly(ymd);
}
function admin_saveWorkbenchDraft(draft, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.saveWorkbenchDraft(draft);
}
function admin_batchUpdateStatuses(updates, transfer, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.batchUpdateEntryStatuses(updates, transfer);
}
function admin_transferToMatrix(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcTransfer.transferToConfirmationMatrix();
}
function admin_createMailDrafts(staffOrItems, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.createDraftsViaCaps(staffOrItems);
}
function admin_sendApprovedDrafts(staffOrItems, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.sendApprovedDraftsViaCaps(staffOrItems);
}
function admin_sendResultMails(staffOrItems, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.sendApprovedDraftsViaCaps(staffOrItems);
}
function admin_archiveBoard(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.archivePeriodBoard();
}

function admin_getSlotPublishPreview(scopeArea, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcSlotPublish.getSlotPublishPreview(scopeArea);
}
function admin_updatePeriodAndSourceSettings(payload, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcSlotPublish.updatePeriodAndSourceSettings(payload);
}
function admin_saveSlotExclusionsAndPublish(payload, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcSlotPublish.saveExclusionsAndPublish(payload);
}

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}