/**
 * 役割: スプレッドシートのカスタムメニュー・トリガー・管理画面API窓口
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();

  const syncMenu = ui.createMenu('📥 最新データ同期（医師情報・時給・休館日）')
    .addItem('① mnysへ最新データを同期請求（時期自動判定・自動反映）', 'menu_requestDoctorInfoAuto')
    .addItem('② 受信確認・ミラー反映 ＆ 募集枠一覧を即時更新', 'menu_pullAndApplyDoctorInfo')
    .addSeparator()
    .addItem('⚡ 自動取込トリガーを有効化（初回のみ）', 'menu_enableAutoPullDoctorInfo');

  const maintMenu = ui.createMenu('⚙️ 保守・初期設定（通常操作不要）')
    .addItem('初期セットアップ（不足シートの自動生成）', 'menu_setupSheets')
    .addSeparator()
    .addItem('🔄 スプシ手動編集後の集計・キャッシュ・ログイン状態リセット', 'menu_resyncAfterManualSheetEdit')
    .addItem('祝日データを内閣府CSVから最新化', 'menu_refreshHolidaysOnly')
    .addItem('拠点アクセス同期・外部マスタ接続テスト', 'menu_syncAccessWithDiag')
    .addSeparator()
    .addItem('⚠️ 期替わり一括リセット（旧応募データをアーカイブ退避して空にする）', 'menu_archiveEntriesOnly');

  ui.createMenu('先行応募管理')
    .addItem('🌐 管理者ワークベンチを開く（Web全画面）', 'menu_openAdminWebUrl')
    .addSeparator()
    .addSubMenu(syncMenu)
    .addSubMenu(maintMenu)
    .addToUi();
}

function menu_openAdminWebUrl() {
  AdminWeb.showUrlLauncherDialog();
}

function admin_saveCustomExecUrl(rawUrl) {
  AdminWeb.assertAdminAccess('');
  return AdminWeb.saveCustomExecUrl(rawUrl);
}

function menu_requestDoctorInfoAuto() {
  const res = SvcDoctorInfoSync.sendUpdateRequest({ scopeArea: 'すべて', sourceType: '' });
  SpreadsheetApp.getActiveSpreadsheet().toast(res.message, '同期リクエスト送信完了', 8);
}

function menu_requestDoctorInfoKansai() { menu_requestDoctorInfoAuto(); }
function menu_requestDoctorInfoKanto()  { menu_requestDoctorInfoAuto(); }
function menu_requestDoctorInfoAll()    { menu_requestDoctorInfoAuto(); }

function menu_pullAndApplyDoctorInfo() {
  const res = SvcDoctorInfoSync.pullAndApplyLatestResponses();
  try { RepoDoctorEmpType.syncInvitedEmpTypes(SpreadsheetApp.getActiveSpreadsheet(), undefined, false); } catch (e) {}
  SpreadsheetApp.getActiveSpreadsheet().toast(res.message, res.appliedCount > 0 ? '✅ ミラー反映完了' : '同期状況', 10);
}

function menu_enableAutoPullDoctorInfo() {
  SvcDoctorInfoSync.setupAutoPullTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast('返信到着時に自動でミラー反映＆募集枠更新を行うトリガーを有効にしました。', '設定完了', 8);
}

function menu_resyncAfterManualSheetEdit() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('CAPS_AUTH_SESSION_EPOCH_V1', String(Date.now()));
  try { RepoDoctorEmpType.syncInvitedEmpTypes(ss, undefined, false); } catch (e) {}

  const res = SvcTransfer.recalculateAndOptionallySort(false);
  if (typeof RepoRecruitmentBoard !== 'undefined') {
    RepoRecruitmentBoard.syncBoardFromEntries(ss);
  }
  const cacheRes = SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
  ss.toast(`希望集約:${res.entryCount}件 / 空き枠カード:${cacheRes.totalCards}件 を再同期しました。`, '再同期完了', 8);
}

function menu_refreshHolidaysOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = RepoCalendar.refreshHolidaysFromCabinetOffice(ss);
  ss.toast(`祝日データ取得: ${res.count}件 ${res.warning || ''}`, '祝日更新', 8);
}

function menu_archiveEntriesOnly() {
  const ui = SpreadsheetApp.getUi();
  const ctx = SvcSlots.getCurrentContext();
  const defaultName = `${ctx.period.fiscalYear - 1}下期_希望集約退避`;
  const resp = ui.prompt(
    '旧応募データのアーカイブ退避',
    `現在の「希望集約」シートの全データを別シートへ退避し、「希望集約」を空にします。\n退避先のシート名を入力してください（例: 2026下期_希望集約）：`,
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const targetName = String(resp.getResponseText() || '').trim() || defaultName;
  const res = SvcNewYearPrep.archiveCurrentEntriesToPeriodSheet(SpreadsheetApp.getActiveSpreadsheet(), targetName);
  PropertiesService.getScriptProperties().setProperty('CAPS_AUTH_SESSION_EPOCH_V1', String(Date.now()));
  SpreadsheetApp.getActiveSpreadsheet().toast(`シート「${res.sheetName}」へ ${res.movedCount} 件退避しました。`, '退避完了', 8);
}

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

function installed_onEdit(e) {
  if (!e || !e.range) return;
  try {
    _enrichInvitedSheetOnEdit(e);
  } catch (err) {
    console.error('installed_onEdit error:', err);
  }
}

function menu_setupSheets() {
  const { period, syncRes } = RepoSheetInit.setupAllSheets();
  const syncMsg = syncRes.ok ? `拠点アクセス同期:${syncRes.total}拠点` : syncRes.message;
  SpreadsheetApp.getActiveSpreadsheet().toast(`確認表(${period.matrixSheetName})準備完了 / ${syncMsg}`, '初期セットアップ完了', 8);
}

function menu_syncAccessWithDiag() {
  const res = RepoSheetInit.syncAccessSheetFromMasters();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    res.ok ? `全${res.total}拠点を同期しました（新規${res.addedCount}件）` : res.message,
    '拠点アクセス同期',
    8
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
function admin_sendInviteMails(items, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcInviteMail.sendInviteMails(items);
}
function admin_resetInviteLock(licenseNo, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcInviteMail.resetInviteSentLock(licenseNo);
}
function admin_updateInvitedDoctorEmpType(licenseNo, empType, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return RepoDoctorEmpType.updateInvitedDoctorEmpType(licenseNo, empType);
}
function admin_sendAgencyMails(items, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAgencyMail.sendAgencyMails(items);
}
function admin_resetAgencyLock(keyOrLicenseNo, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAgencyMail.resetAgencyMailLock(keyOrLicenseNo);
}
function admin_sendM3AgencyMails(items, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAgencyMail.sendAgencyMails(items);
}
function admin_resetM3AgencyLock(keyOrLicenseNo, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAgencyMail.resetAgencyMailLock(keyOrLicenseNo);
}
function admin_archiveBoard(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.archivePeriodBoard();
}

function admin_getSlotPublishInitConfig(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcSlotPublish.getSlotPublishInitConfig();
}
function admin_updateEntryDeadlineAndLock(payload, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcSlotPublish.updateEntryDeadlineAndLock(payload);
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

function admin_requestDoctorInfoSync(payload, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcDoctorInfoSync.sendUpdateRequest(payload || {});
}
function admin_pullAndApplyDoctorInfoSync(mirrorUrl, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcDoctorInfoSync.pullAndApplyLatestResponses(mirrorUrl);
}
function admin_bindMirrorUrlToSettings(mirrorUrl, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcDoctorInfoSync.applyMirrorUrlToSettingsOnly(mirrorUrl);
}
function admin_getDoctorInfoSyncStatus(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcDoctorInfoSync.getSyncStatus();
}

function admin_getConfirmedCsvPreview(opts, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcConfirmedCsv.getPreview(opts || {});
}
function admin_markConfirmedCsvExported(entryIds, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcConfirmedCsv.markExported(entryIds || []);
}
function admin_resetConfirmedCsvMark(entryIds, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcConfirmedCsv.resetCsvExportedMarks(entryIds || []);
}

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}