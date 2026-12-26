/**
 * 役割: 「ナイズ同期ミラー」の取得／自動生成、本体「設定」シートへのURL紐づけ、エリア別シート書込と世代退避アーカイブ
 * 依存: 00_Config.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 15_Repo_SlotExclusions.gs, 42_DocSync_Crypto.gs
 */
const DocSyncMirror = (() => {
  const MAX_ARCHIVE_TABS = 12;

  function getConfiguredMirrorUrl() {
    const savedId = PropertiesService.getScriptProperties().getProperty(DocSyncCrypto.PROPS.UNIFIED_MIRROR_ID);
    if (savedId) return `https://docs.google.com/spreadsheets/d/${savedId}/edit`;
    return DocSyncCrypto.DEFAULT_MIRROR_URL;
  }

  function ensureUnifiedMirrorSpreadsheet(mainSs, customMirrorUrlOpt) {
    const props = PropertiesService.getScriptProperties();
    const candidates = [
      UtilText.parseSpreadsheetUrl(customMirrorUrlOpt).spreadsheetId,
      props.getProperty(DocSyncCrypto.PROPS.UNIFIED_MIRROR_ID),
      UtilText.parseSpreadsheetUrl(DocSyncCrypto.DEFAULT_MIRROR_URL).spreadsheetId
    ].filter(id => id && !DocSyncCrypto.OLD_MNYS_IDS.has(id));

    for (let i = 0; i < candidates.length; i++) {
      try {
        const ss = SpreadsheetApp.openById(candidates[i]);
        ss.getSheets();
        props.setProperty(DocSyncCrypto.PROPS.UNIFIED_MIRROR_ID, ss.getId());
        return { ss, autoCreated: false };
      } catch (e) {}
    }

    const created = SpreadsheetApp.create('ナイズ同期ミラー（CAPS側自動生成）');
    try {
      const mainFile = DriveApp.getFileById(mainSs.getId());
      const parents = mainFile.getParents();
      if (parents.hasNext()) {
        DriveApp.getFileById(created.getId()).moveTo(parents.next());
      }
    } catch (e) {}
    props.setProperty(DocSyncCrypto.PROPS.UNIFIED_MIRROR_ID, created.getId());
    return { ss: created, autoCreated: true };
  }

  function bindSettingsToMirror(mainSs, mirrorUrlInput) {
    const { ss: mirrorSs, autoCreated } = ensureUnifiedMirrorSpreadsheet(mainSs, mirrorUrlInput);
    const baseMirrorUrl = `https://docs.google.com/spreadsheets/d/${mirrorSs.getId()}/edit`;
    const K = Config.SETTING_KEYS;
    const cfg = RepoSheetInit.readSettingsMap(mainSs);

    const mirrorHasBase = mirrorSs.getSheets().some(s => /^(拠点名|拠点マスタ)/.test(s.getName()));
    const mainHasBase = mainSs.getSheets().some(s => /^(拠点名|拠点マスタ)/.test(s.getName()));
    const baseTargetUrl = mirrorHasBase ? baseMirrorUrl : (mainHasBase ? `https://docs.google.com/spreadsheets/d/${mainSs.getId()}/edit` : baseMirrorUrl);

    const mirrorHasWage = mirrorSs.getSheets().some(s => /時給/.test(s.getName()) && !/特別|医師/.test(s.getName()));
    const mainHasWage = mainSs.getSheets().some(s => /時給/.test(s.getName()) && !/特別|医師/.test(s.getName()));
    const wageTargetUrl = mirrorHasWage ? baseMirrorUrl : (mainHasWage ? `https://docs.google.com/spreadsheets/d/${mainSs.getId()}/edit` : baseMirrorUrl);

    RepoSlotExclusions.setSettingValue(mainSs, K.URL_BASE_MASTER, baseTargetUrl, 'ナイズ同期ミラー（拠点マスタ）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_WAGE_MASTER, wageTargetUrl, 'ナイズ同期ミラー（時給マスタ）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_CLOSED_DAYS, baseMirrorUrl, 'ナイズ同期ミラー（休館日）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO, baseMirrorUrl, 'ナイズ同期ミラー（共通）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO_KANSAI, `${baseMirrorUrl}#area=関西`, '関西専用ミラータブ参照');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO_KANTO, `${baseMirrorUrl}#area=関東`, '関東専用ミラータブ参照');

    [K.URL_DOCTOR_MASTER, K.URL_ACCESS_MASTER].forEach(key => {
      const curId = UtilText.parseSpreadsheetUrl(cfg[key]).spreadsheetId;
      if (curId && DocSyncCrypto.OLD_MNYS_IDS.has(curId)) {
        RepoSlotExclusions.setSettingValue(mainSs, key, '', 'CAPS側シート使用時のみ入力');
      }
    });

    return {
      ok: true,
      mirrorId: mirrorSs.getId(),
      mirrorTitle: mirrorSs.getName(),
      mirrorUrl: baseMirrorUrl,
      autoCreated
    };
  }

  function writePlainSheet(targetSs, sheetName, values) {
    if (!sheetName || !Array.isArray(values) || values.length === 0 || !values[0] || values[0].length === 0) return false;
    let sh = targetSs.getSheetByName(sheetName);
    if (!sh) sh = targetSs.insertSheet(sheetName);
    else sh.clearContents();
    sh.getRange(1, 1, values.length, values[0].length).setValues(values);
    sh.setFrozenRows(1);
    return true;
  }

  function archiveAndWriteAreaDoctorSheets(mirrorSs, areaName, incomingSheets) {
    const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmm');
    const archivedNames = [];

    (incomingSheets || []).forEach(shData => {
      if (!shData || !shData.sheetName || !Array.isArray(shData.values) || shData.values.length === 0) return;
      const baseName = String(shData.sheetName).replace(/_(関西|関東)$/, '');
      const areaTabName = `${baseName}_${areaName}`;

      const existing = mirrorSs.getSheetByName(areaTabName);
      if (existing && existing.getLastRow() >= 2) {
        const archCopy = existing.copyTo(mirrorSs);
        const archName = `退避_${areaName}_${stamp}_${baseName}`.slice(0, 95);
        archCopy.setName(archName);
        archivedNames.push(archName);
      }

      writePlainSheet(mirrorSs, areaTabName, shData.values);
    });

    const archiveSheets = mirrorSs.getSheets()
      .filter(s => /^退避_/.test(s.getName()))
      .sort((a, b) => a.getName().localeCompare(b.getName(), 'ja'));
    while (archiveSheets.length > MAX_ARCHIVE_TABS) {
      const oldest = archiveSheets.shift();
      try { mirrorSs.deleteSheet(oldest); } catch (e) {}
    }

    return { archivedNames };
  }

  function cleanupUnrelatedMirrorSheets(mirrorSs) {
    mirrorSs.getSheets().forEach(sh => {
      const name = String(sh.getName() || '').trim();
      if (name === 'シート1' && sh.getLastRow() === 0 && mirrorSs.getSheets().length > 1) {
        try { mirrorSs.deleteSheet(sh); } catch (e) {}
        return;
      }
      if (/特別時給|2025時給|新規\)_/.test(name)) {
        try { mirrorSs.deleteSheet(sh); } catch (e) {}
      }
    });
  }

  return Object.freeze({
    getConfiguredMirrorUrl,
    ensureUnifiedMirrorSpreadsheet,
    bindSettingsToMirror,
    writePlainSheet,
    archiveAndWriteAreaDoctorSheets,
    cleanupDefaultBlankSheet: cleanupUnrelatedMirrorSheets
  });
})();