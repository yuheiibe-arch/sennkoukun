/**
 * 役割: スプレッドシートのカスタムメニュー・トリガー・管理画面API窓口
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();

  const syncMenu = ui.createMenu('📥 医師情報・マスタ同期（ナイズ同期ミラー連携）')
    .addItem('① 関西エリアの最新データをmnysへ請求（関西先行・他エリア保護）', 'menu_requestDoctorInfoKansai')
    .addItem('② 関東エリアの最新データをmnysへ請求（関西データを上書きせず追加）', 'menu_requestDoctorInfoKanto')
    .addItem('③ 全国（関西＋関東）一括で最新データを請求', 'menu_requestDoctorInfoAll')
    .addSeparator()
    .addItem('🔄 届いた暗号化メールをミラーへ取込 ＆ アーカイブ ＆ 最新募集枠作成', 'menu_pullAndApplyDoctorInfo')
    .addSeparator()
    .addItem('⚡ 返信の自動取込トリガー（5分間隔）を有効化', 'menu_enableAutoPullDoctorInfo');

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

function _menuRequestDocInfoByScope(scopeArea) {
  const ui = SpreadsheetApp.getUi();
  const ctx = SvcSlots.getCurrentContext();
  const confirm = ui.alert(
    `最新データの更新請求（${scopeArea}）`,
    `mnys側へ「${ctx.period.periodLabel}（${scopeArea}）」の医師情報・拠点・時給・休館日を暗号化メールで請求します。\n※関西と関東はミラー内で独立タブ（_関西／_関東）に分離保存され、上書きされません。\n\n送信しますか？`,
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;
  const res = SvcDoctorInfoSync.sendUpdateRequest({ scopeArea, sourceType: 'production' });
  ui.alert('更新請求を送信しました', `${res.message}\n\n約1分後に「🔄 届いた暗号化メールをミラーへ取込...」を実行してください。`, ui.ButtonSet.OK);
}

function menu_requestDoctorInfoKansai() { _menuRequestDocInfoByScope('関西'); }
function menu_requestDoctorInfoKanto()  { _menuRequestDocInfoByScope('関東'); }
function menu_requestDoctorInfoAll()    { _menuRequestDocInfoByScope('すべて'); }

function menu_pullAndApplyDoctorInfo() {
  const ui = SpreadsheetApp.getUi();
  const res = SvcDoctorInfoSync.pullAndApplyLatestResponses();
  ui.alert(res.appliedCount > 0 ? '✅ ミラー取込・募集枠更新完了' : '確認結果', res.message, ui.ButtonSet.OK);
}

function menu_enableAutoPullDoctorInfo() {
  SvcDoctorInfoSync.setupAutoPullTrigger();
  SpreadsheetApp.getUi().alert('設定完了', '返信メールが届き次第5分以内に自動でミラー反映＆募集枠更新まで行うトリガーを有効にしました。', SpreadsheetApp.getUi().ButtonSet.OK);
}

function menu_resyncAfterManualSheetEdit() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const newEpoch = String(Date.now());
  PropertiesService.getScriptProperties().setProperty('CAPS_AUTH_SESSION_EPOCH_V1', newEpoch);

  const res = SvcTransfer.recalculateAndOptionallySort(false);
  if (typeof RepoRecruitmentBoard !== 'undefined') {
    RepoRecruitmentBoard.syncBoardFromEntries(ss);
  }
  const cacheRes = SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
  ui.alert(
    '再同期・ログイン状態リセット完了',
    [
      `現在の希望集約データ: ${res.entryCount} 件`,
      `配信空き枠キャッシュ再計算: ${cacheRes.totalCards} 件（集計時刻: ${cacheRes.builtAt}）`,
      '・月間集計シート／募集枠一覧シート／Web空き枠キャッシュを最新化しました。',
      '・医師画面をリロードすると初回ログイン画面（医籍番号入力）から始まります。'
    ].join('\n'),
    ui.ButtonSet.OK
  );
}

function menu_refreshHolidaysOnly() {
  const ui = SpreadsheetApp.getUi();
  const res = RepoCalendar.refreshHolidaysFromCabinetOffice(SpreadsheetApp.getActiveSpreadsheet());
  ui.alert(
    '祝日データ更新',
    `取得件数: ${res.count} 件${res.warning ? '\n注意: ' + res.warning : '\n最新の祝日データを反映しました。'}`,
    ui.ButtonSet.OK
  );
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
  ui.alert('退避完了', `シート「${res.sheetName}」へ ${res.movedCount} 件退避し、希望集約シートおよび医師ログインセッションをリセットしました。`, ui.ButtonSet.OK);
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
function admin_sendInviteMails(items, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcInviteMail.sendInviteMails(items);
}
function admin_resetInviteLock(licenseNo, adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcInviteMail.resetInviteSentLock(licenseNo);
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

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}