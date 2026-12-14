/**
 * 役割: スプレッドシートのカスタムメニュー・onEditイベント・管理者ワークベンチおよびメール確認ダイアログの接続
 * 依存するファイル: 00_Config.gs, 10_Repo_*.gs, 30_Svc_Slots.gs, 30_Svc_Transfer.gs, 30_Svc_Mail.gs, 30_Svc_Admin.gs, 41_AdminWeb.gs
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

function _normHeaderForEnrich(h) {
  return String(h || '').normalize('NFKC').replace(/[\r\n\s]+/g, '').trim();
}

function _normalizeLicenseId(val) {
  const half = String(val === null || val === undefined ? '' : val)
    .normalize('NFKC')
    .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
    .replace(/[^0-9]/g, '')
    .trim();
  return half.replace(/^0+/, '') || half;
}

function _buildDoctorMasterLookupMap(testEmail) {
  const fallbackMail = String(testEmail || ADMIN_TEST_MAIL).trim();
  const map = new Map();
  if (!DOCTOR_MASTER_SPREADSHEET_ID) return map;

  const masterSs = SpreadsheetApp.openById(DOCTOR_MASTER_SPREADSHEET_ID);
  masterSs.getSheets().forEach(mSh => {
    const lastRow = mSh.getLastRow();
    const lastCol = mSh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;

    const vals = mSh.getDataRange().getDisplayValues();
    let hRow = -1;
    let licCols = [];
    let fullNameCol = -1;
    let lastNameCol = -1;
    let firstNameCol = -1;
    let mailCol = -1;
    let prefCol = -1;
    let deptCol = -1;

    for (let r = 0; r < Math.min(10, vals.length); r++) {
      const rn = vals[r].map(_normHeaderForEnrich);
      const foundLic = [];
      rn.forEach((h, idx) => {
        if (h === '医籍登録番号' || h === '医籍番号' || h.indexOf('医籍') !== -1) {
          foundLic.push(idx);
        }
      });
      if (foundLic.length > 0) {
        hRow = r;
        licCols = foundLic;
        fullNameCol = rn.findIndex(h => h === '姓名' || h === '氏名' || h === '医師名');
        lastNameCol = rn.findIndex(h => h === '姓');
        firstNameCol = rn.findIndex(h => h === '名');
        mailCol = rn.findIndex(h => h === 'メールアドレス' || h.indexOf('メール') !== -1);
        prefCol = rn.findIndex(h => h === '都道府県');
        deptCol = rn.findIndex(h => h === '診療科目' || h === '診療科');
        break;
      }
    }
    if (hRow < 0) return;

    for (let r = hRow + 1; r < vals.length; r++) {
      const row = vals[r];
      const joinedName = fullNameCol >= 0
        ? String(row[fullNameCol] || '').trim()
        : [
            lastNameCol >= 0 ? row[lastNameCol] : '',
            firstNameCol >= 0 ? row[firstNameCol] : ''
          ].map(s => String(s || '').trim()).filter(Boolean).join(' ');
      const mail = mailCol >= 0 ? String(row[mailCol] || '').trim() : '';
      const pref = prefCol >= 0 ? String(row[prefCol] || '').trim() : '';
      const dept = deptCol >= 0 ? String(row[deptCol] || '').trim() : '';

      licCols.forEach(cIdx => {
        const norm = _normalizeLicenseId(row[cIdx]);
        if (norm && !map.has(norm)) {
          map.set(norm, {
            name: joinedName,
            email: mail || fallbackMail,
            area: pref,
            dept
          });
        }
      });
    }
  });

  return map;
}

function _enrichInvitedSheetOnEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const invitedName = (typeof Config !== 'undefined' && Config.SHEETS && Config.SHEETS.INVITED)
    ? Config.SHEETS.INVITED
    : '招待医師';
  if (sh.getName() !== invitedName) return;

  const startRow = e.range.getRow();
  const numRows = e.range.getNumRows();
  const startCol = e.range.getColumn();
  const numCols = e.range.getNumColumns();
  if (startRow < 2) return;

  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(_normHeaderForEnrich);
  const licColIdx = headers.findIndex(h => h === '医籍番号' || h === '医籍登録番号' || h.indexOf('医籍') !== -1);
  if (licColIdx < 0) return;

  const licCol1Based = licColIdx + 1;
  if (startCol > licCol1Based || (startCol + numCols - 1) < licCol1Based) return;

  const nameColIdx = headers.findIndex(h => h === '氏名' || h === '姓名' || h === '医師名' || h.indexOf('氏名') !== -1);
  const emailColIdx = headers.findIndex(h => h === 'メールアドレス' || h.indexOf('メール') !== -1 || h.toLowerCase().indexOf('mail') !== -1);
  const areaColIdx = headers.findIndex(h => h === 'エリア' || h === '都道府県' || h.indexOf('エリア') !== -1);
  const deptColIdx = headers.findIndex(h => h === '診療科' || h.indexOf('診療科') !== -1);

  const masterMap = _buildDoctorMasterLookupMap(ADMIN_TEST_MAIL);
  if (masterMap.size === 0) return;

  for (let r = startRow; r < startRow + numRows; r++) {
    const rawLic = String(sh.getRange(r, licCol1Based).getDisplayValue() || '').trim();
    const normLic = _normalizeLicenseId(rawLic);
    if (!normLic) continue;

    const hit = masterMap.get(normLic);
    if (!hit) continue;

    if (nameColIdx >= 0 && hit.name) {
      const c = sh.getRange(r, nameColIdx + 1);
      if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.name);
    }
    if (emailColIdx >= 0 && hit.email) {
      const c = sh.getRange(r, emailColIdx + 1);
      if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.email);
    }
    if (areaColIdx >= 0 && hit.area) {
      const c = sh.getRange(r, areaColIdx + 1);
      if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.area);
    }
    if (deptColIdx >= 0 && hit.dept) {
      const c = sh.getRange(r, deptColIdx + 1);
      if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.dept);
    }
  }
}

function onEdit(e) {
  if (!e || !e.range) return;

  try {
    _enrichInvitedSheetOnEdit(e);
  } catch (err) {
    console.error('_enrichInvitedSheetOnEdit error:', err);
  }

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
function admin_archiveBoard(adminKey) {
  AdminWeb.assertAdminAccess(adminKey);
  return SvcAdmin.archivePeriodBoard();
}

function trigger_dailyRefresh() {
  SvcSlots.rebuildSlotsCache({ refreshHolidays: true, refreshCoords: true });
}