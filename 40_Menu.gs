/**
 * 役割: スプレッドシートのカスタムメニュー・トリガー・管理者ワークベンチおよびメール確認ダイアログの接続
 * 依存するファイル: 00_Config.gs, 10_Repo_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin.gs, 30_Svc_Admin_Board.gs, 41_AdminWeb.gs
 */

const ADMIN_TEST_MAIL = 'yuhei.ibe@mnys.jp';
const DOCTOR_MASTER_SPREADSHEET_ID = '1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc';

function includeHtml(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('先行応募管理')
    .addItem('1. 初期セットアップ（全シート自動生成＆拠点同期）', 'menu_setupSheets')
    .addItem('2. 拠点アクセス同期・外部マスタ接続テスト', 'menu_syncAccessWithDiag')
    .addToUi();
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
function admin_createMailDrafts(staff, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.createDraftsViaCaps(staff);
}
function admin_sendApprovedDrafts(staff, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.sendApprovedDraftsViaCaps(staff);
}
function admin_sendResultMails(staff, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcMail.sendApprovedDraftsViaCaps(staff);
}
function admin_archiveBoard(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.archivePeriodBoard();
}

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}