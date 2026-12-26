/**
 * 役割: 設定シートの医師マスタからの医籍番号照合による招待医師シートの自動補完＋ミラー医師情報からの雇用形態（常勤／定非／スポット）自動セット
 * 依存するファイル: 00_Config.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 12_Repo_DoctorEmpType.gs
 */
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

function _toFixedRegionArea(rawAreaOrPref) {
  const s = String(rawAreaOrPref || '').normalize('NFKC').trim();
  if (!s) return '関東';
  if (s === '関西' || ['大阪', '大阪府', '京都', '京都府', '兵庫', '兵庫県', '奈良', '奈良県', '和歌山', '和歌山県', '滋賀', '滋賀県'].some(k => s.indexOf(k) !== -1)) {
    return '関西';
  }
  return '関東';
}

function _resolveDoctorMasterSpreadsheetId() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = RepoSheetInit.readSettingsMap(ss);
    const urlOrId = cfg[Config.SETTING_KEYS.URL_DOCTOR_MASTER] || '';
    const parsed = UtilText.parseSpreadsheetUrl(urlOrId);
    if (parsed && parsed.spreadsheetId) return parsed.spreadsheetId;
  } catch (e) {}
  return '';
}

function _buildDoctorMasterLookupMap(fallbackEmailOpt) {
  const fallbackMail = String(fallbackEmailOpt || '').trim();
  const map = new Map();
  const masterId = _resolveDoctorMasterSpreadsheetId();
  if (!masterId) return map;

  const masterSs = SpreadsheetApp.openById(masterId);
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
        prefCol = rn.findIndex(h => h === '都道府県' || h === 'エリア');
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
      const rawPref = prefCol >= 0 ? String(row[prefCol] || '').trim() : '';
      const fixedArea = _toFixedRegionArea(rawPref);

      licCols.forEach(cIdx => {
        const norm = _normalizeLicenseId(row[cIdx]);
        if (norm && !map.has(norm)) {
          map.set(norm, {
            name: joinedName,
            email: mail || fallbackMail,
            area: fixedArea,
            dept: '小児科'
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

  const colMap = RepoDoctorEmpType.ensureInvitedSheetColumns(sh);
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(_normHeaderForEnrich);
  const licColIdx = headers.findIndex(h => h === '医籍番号' || h === '医籍登録番号' || h.indexOf('医籍') !== -1);
  const nameColIdx = headers.findIndex(h => h === '氏名' || h === '姓名' || h === '医師名' || h.indexOf('氏名') !== -1);
  const empColIdx = colMap['雇用形態'] !== undefined ? colMap['雇用形態'] : headers.indexOf('雇用形態');
  if (licColIdx < 0) return;

  const licCol1 = licColIdx + 1;
  const nameCol1 = nameColIdx + 1;
  const endCol = startCol + numCols - 1;
  const touchedLic = startCol <= licCol1 && endCol >= licCol1;
  const touchedName = nameColIdx >= 0 && startCol <= nameCol1 && endCol >= nameCol1;
  const touchedEmp = empColIdx >= 0 && startCol <= (empColIdx + 1) && endCol >= (empColIdx + 1);
  if (!touchedLic && !touchedName && !touchedEmp) return;

  const emailColIdx = headers.findIndex(h => h === 'メールアドレス' || h.indexOf('メール') !== -1 || h.toLowerCase().indexOf('mail') !== -1);
  const areaColIdx = headers.findIndex(h => h === 'エリア' || h === '都道府県' || h.indexOf('エリア') !== -1);
  const deptColIdx = headers.findIndex(h => h === '診療科' || h.indexOf('診療科') !== -1);

  const masterMap = touchedLic ? _buildDoctorMasterLookupMap('') : new Map();
  const empLookup = RepoDoctorEmpType.buildMirrorEmpTypeLookup(undefined, sh.getParent());

  for (let r = startRow; r < startRow + numRows; r++) {
    const rawLic = String(sh.getRange(r, licCol1).getDisplayValue() || '').trim();
    const normLic = _normalizeLicenseId(rawLic);

    if (touchedLic && normLic && masterMap.size > 0) {
      const hit = masterMap.get(normLic);
      if (hit) {
        if (nameColIdx >= 0 && hit.name) {
          const c = sh.getRange(r, nameColIdx + 1);
          if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.name);
        }
        if (emailColIdx >= 0 && hit.email) {
          const c = sh.getRange(r, emailColIdx + 1);
          if (!String(c.getDisplayValue() || '').trim()) c.setValue(hit.email);
        }
        if (areaColIdx >= 0) {
          const c = sh.getRange(r, areaColIdx + 1);
          const curVal = String(c.getDisplayValue() || '').trim();
          if (!curVal || (curVal !== '関東' && curVal !== '関西')) c.setValue(hit.area);
        }
        if (deptColIdx >= 0) {
          const c = sh.getRange(r, deptColIdx + 1);
          const curDept = String(c.getDisplayValue() || '').trim();
          if (!curDept || curDept !== '小児科') c.setValue('小児科');
        }
      }
    }

    if (empColIdx >= 0) {
      const empCell = sh.getRange(r, empColIdx + 1);
      const curEmp = RepoDoctorEmpType.normalizeEmpType(empCell.getDisplayValue());
      const curName = nameColIdx >= 0 ? String(sh.getRange(r, nameCol1).getDisplayValue() || '').trim() : '';
      if (!curEmp && (normLic || curName)) {
        empCell.setValue(RepoDoctorEmpType.detectEmpTypeFromMirror(rawLic, curName, empLookup));
      }
    }
  }
}