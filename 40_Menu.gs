/**
 * 役割: スプレッドシートのカスタムメニュー・onEditイベント・管理者ワークベンチおよびメール確認ダイアログの接続
 * 依存するファイル: 00_Config.gs, 10_Repo_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin.gs
 */

function includeHtml(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('先行応募管理')
    .addItem('0. 管理者ワークベンチを開く（時間割・採用・メール・統計）', 'menu_openAdminWorkbench')
    .addSeparator()
    .addItem('1. 初期セットアップ（全シート自動生成＆拠点同期）', 'menu_setupSheets')
    .addItem('2. 外部マスタ動的接続テスト', 'menu_diagnoseMasters')
    .addItem('3. 拠点アクセスシートを外部マスタから同期', 'menu_syncAccessSheet')
    .addItem('4. 送信連携の共通秘密鍵を設定', 'menu_setMailRelaySecret')
    .addSeparator()
    .addItem('5. 招待医師の氏名・送信先を医師マスタから補完', 'menu_enrichInvitedDoctors')
    .addItem('6. 祝日・座標・空き枠一覧を更新', 'menu_refreshAllCaches')
    .addItem('7. 解析エラーシートを開く', 'menu_openErrorsSheet')
    .addSeparator()
    .addItem('8. 希望集約の並び替え・重複／月間上限チェック', 'menu_sortAndCheckEntries')
    .addItem('9. 先行応募確認表へ転記', 'menu_transferToMatrix')
    .addItem('10. 結果メールを送る（下書き作成・確認・送信）', 'menu_openMailDialog')
    .addToUi();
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

function menu_openAdminWorkbench() {
  const html = HtmlService.createTemplateFromFile('dlg_admin')
    .evaluate()
    .setWidth(1140)
    .setHeight(740);
  SpreadsheetApp.getUi().showModalDialog(html, '先行応募 管理者ワークベンチ');
}

function menu_setupSheets() {
  const ui = SpreadsheetApp.getUi();
  const { period, syncRes } = RepoSheetInit.setupAllSheets();
  const syncMsg = syncRes.ok
    ? `拠点アクセス同期: 全${syncRes.total}拠点（新規 ${syncRes.addedCount}件 / 登録反映 ${syncRes.urlUpdatedCount}件）`
    : `拠点アクセス同期: ${syncRes.message}`;
  ui.alert('初期セットアップ完了', `全シートおよび確認表(${period.matrixSheetName})を準備しました。\n対象期間: ${period.periodLabel}\n${syncMsg}`, ui.ButtonSet.OK);
}

function menu_diagnoseMasters() {
  const ui = SpreadsheetApp.getUi();
  const diag = RepoSheetInit.diagnoseExternalMasters();
  ui.alert(`外部マスタ動的接続テスト（${diag.period.periodLabel}）`, diag.lines.join('\n'), ui.ButtonSet.OK);
}

function menu_syncAccessSheet() {
  const ui = SpreadsheetApp.getUi();
  const res = RepoSheetInit.syncAccessSheetFromMasters();
  if (!res.ok) { ui.alert('同期エラー', res.message, ui.ButtonSet.OK); return; }
  ui.alert('拠点アクセス同期完了', `全 ${res.total} 拠点を同期しました（新規 ${res.addedCount}件 / 登録反映 ${res.urlUpdatedCount}件）`, ui.ButtonSet.OK);
}

function menu_setMailRelaySecret() {
  const ui = SpreadsheetApp.getUi();
  const prompt = ui.prompt(
    '送信連携 共通秘密鍵の設定',
    '送信側と同じ秘密鍵（16文字以上のランダム文字列）を入力してください：',
    ui.ButtonSet.OK_CANCEL
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) return;
  SvcMail.setRelaySecret(prompt.getResponseText());
  ui.alert('設定完了', '共通秘密鍵を安全に保存しました。', ui.ButtonSet.OK);
}

function menu_enrichInvitedDoctors() {
  const ui = SpreadsheetApp.getUi();
  const res = RepoDoctor.enrichInvitedDoctorsFromMaster();
  const miss = res.notFound.length > 0 ? `\n医師マスタ未一致: ${res.notFound.join(', ')}` : '';
  ui.alert('招待医師マスタ補完完了', `登録 ${res.total} 名中、${res.updated} 名の情報を補完しました。${miss}`, ui.ButtonSet.OK);
}

function menu_refreshAllCaches() {
  const ui = SpreadsheetApp.getUi();
  SpreadsheetApp.getActiveSpreadsheet().toast('祝日一覧・拠点座標・募集枠一覧を更新中です...', '更新中', 15);
  const res = SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
  const boardRes = (typeof RepoRecruitmentBoard !== 'undefined') ? RepoRecruitmentBoard.generateRecruitmentBoard() : null;
  const boardMsg = boardRes ? `\n募集枠一覧: ${boardRes.slotCount.toLocaleString()} 枠を更新` : '';
  ui.alert('更新完了', `対象: ${res.period.periodLabel}\n空き枠カード数: ${res.totalCards.toLocaleString()} 件${boardMsg}\n解析警告: ${res.errorCount} 件`, ui.ButtonSet.OK);
}

function menu_openErrorsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(Config.SHEETS.ERRORS);
  if (sh) ss.setActiveSheet(sh);
}

function menu_sortAndCheckEntries() {
  const ui = SpreadsheetApp.getUi();
  const res = SvcTransfer.recalculateAndOptionallySort(true);
  if (typeof RepoRecruitmentBoard !== 'undefined') {
    RepoRecruitmentBoard.syncBoardFromEntries(SpreadsheetApp.getActiveSpreadsheet());
  }
  const warn = res.overLimitAlerts.length > 0 ? `\n\n【月間80時間超過】\n${res.overLimitAlerts.join('\n')}` : '\n\n月間80時間超過の医師はいません。';
  ui.alert('並び替え・チェック完了', `全 ${res.entryCount} 件を整列し、重複・月間累計を更新しました。${warn}`, ui.ButtonSet.OK);
}

function menu_transferToMatrix() {
  const ui = SpreadsheetApp.getUi();
  const res = SvcTransfer.transferToConfirmationMatrix();
  const warn = res.overLimitAlerts.length > 0 ? `\n\n【月間80時間超過】\n${res.overLimitAlerts.join('\n')}` : '';
  ui.alert('先行応募確認表へ転記完了', `シート「${res.sheetName}」へ招待医師 ${res.doctorCount} 名分を転記しました。${warn}`, ui.ButtonSet.OK);
}

function menu_openMailDialog() {
  const html = HtmlService.createTemplateFromFile('dlg_mail')
    .evaluate()
    .setWidth(780)
    .setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(html, '結果メールの下書き作成・確認・一括送信');
}

function dlg_getMailTargets(staffName) { return SvcMail.getPendingMailTargets(staffName); }
function dlg_createDrafts(staffName)   { return SvcMail.createDraftsViaCaps(staffName); }
function dlg_sendDrafts(staffName)     { return SvcMail.sendApprovedDraftsViaCaps(staffName); }

function admin_getWorkbenchPayload(ymd) { return SvcAdmin.getWorkbenchPayload(ymd); }
function admin_saveWorkbenchDraft(draft) { return SvcAdmin.saveWorkbenchDraft(draft); }
function admin_batchUpdateStatuses(updates, transfer) { return SvcAdmin.batchUpdateEntryStatuses(updates, transfer); }
function admin_createMailDrafts(staff) { return SvcMail.createDraftsViaCaps(staff); }
function admin_sendApprovedDrafts(staff) { return SvcMail.sendApprovedDraftsViaCaps(staff); }
function admin_archiveBoard() { return SvcAdmin.archivePeriodBoard(); }

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}