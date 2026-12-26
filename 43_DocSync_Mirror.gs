/**
 * 役割: 「ナイズ同期ミラー」の取得、設定シートへのURL自動紐づけ、全国共通医師シート書込と世代退避アーカイブ、不要シートの動的整理
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_SheetInit.gs, 15_Repo_SlotExclusions.gs, 42_DocSync_Crypto.gs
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
        normalizeLegacyAreaDoctorTabs(ss);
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

  /** 旧「_関西」「_関東」付き医師シートを全国共通名（常勤{年度}年度 / 定期非常勤{年度}年度）へ自動統合する */
  function normalizeLegacyAreaDoctorTabs(mirrorSs) {
    if (!mirrorSs) return;
    const re = /^(常勤|定期非常勤)(\d{4}年度)_(関西|関東)$/;
    mirrorSs.getSheets().forEach(sh => {
      const name = String(sh.getName() || '').trim();
      const m = name.match(re);
      if (!m) return;
      const unifiedName = `${m[1]}${m[2]}`;
      const existingUnified = mirrorSs.getSheetByName(unifiedName);
      if (!existingUnified) {
        try { sh.setName(unifiedName); } catch (e) {}
      } else if (existingUnified.getLastRow() >= 2 && mirrorSs.getSheets().length > 1) {
        try { mirrorSs.deleteSheet(sh); } catch (e) {}
      }
    });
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
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO, baseMirrorUrl, 'ナイズ同期ミラー（全国共通）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO_KANSAI, baseMirrorUrl, 'ナイズ同期ミラー（全国共通）');
    RepoSlotExclusions.setSettingValue(mainSs, K.URL_DOCTOR_INFO_KANTO, baseMirrorUrl, 'ナイズ同期ミラー（全国共通）');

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

  /** 全国共通の医師シート（常勤{年度}年度 / 定期非常勤{年度}年度）として保存し、旧版を退避する */
  function archiveAndWriteDoctorSheets(mirrorSs, incomingSheets) {
    normalizeLegacyAreaDoctorTabs(mirrorSs);
    const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmm');
    const archivedNames = [];
    const writtenNames = [];

    (incomingSheets || []).forEach(shData => {
      if (!shData || !shData.sheetName || !Array.isArray(shData.values) || shData.values.length === 0) return;
      const cleanName = String(shData.sheetName).replace(/_(関西|関東)$/, '').trim();

      const existing = mirrorSs.getSheetByName(cleanName);
      if (existing && existing.getLastRow() >= 2) {
        const archCopy = existing.copyTo(mirrorSs);
        const archName = `退避_${stamp}_${cleanName}`.slice(0, 95);
        archCopy.setName(archName);
        archivedNames.push(archName);
      }

      if (writePlainSheet(mirrorSs, cleanName, shData.values)) {
        writtenNames.push(cleanName);
      }

      ['関西', '関東'].forEach(area => {
        const legacy = mirrorSs.getSheetByName(`${cleanName}_${area}`);
        if (legacy && mirrorSs.getSheets().length > 1) {
          try { mirrorSs.deleteSheet(legacy); } catch (e) {}
        }
      });
    });

    const archiveSheets = mirrorSs.getSheets()
      .filter(s => /^退避_/.test(s.getName()))
      .sort((a, b) => a.getName().localeCompare(b.getName(), 'ja'));
    while (archiveSheets.length > MAX_ARCHIVE_TABS) {
      const oldest = archiveSheets.shift();
      try { mirrorSs.deleteSheet(oldest); } catch (e) {}
    }

    return { archivedNames, writtenNames };
  }

  function archiveAndWriteAreaDoctorSheets(mirrorSs, _areaName, incomingSheets) {
    return archiveAndWriteDoctorSheets(mirrorSs, incomingSheets);
  }

  /**
   * ミラー内の不要シートを対象年度・期に応じて動的に整理する（年号ハードコードなし）
   * - 「拠点名」「拠点マスタ」「退避_*」は常に保護
   * - 空の初期「シート1」、「特別時給*」、「*(新規)*」を削除
   * - 対象年度・期の時給シートが存在する場合、それ以外の古い年度・期の時給シートを自動削除
   */
  function cleanupUnrelatedMirrorSheets(mirrorSs, targetFyOpt, targetTermOpt) {
    normalizeLegacyAreaDoctorTabs(mirrorSs);

    const autoPeriod = UtilDate.resolveTargetPeriod(new Date(), targetFyOpt || '', targetTermOpt || '自動', true);
    const fy = String(targetFyOpt || autoPeriod.fiscalYear).trim();
    const term = String(targetTermOpt || autoPeriod.term).trim();
    const exactTargetWage = `${fy}${term}時給`;

    const hasExactTargetWage = mirrorSs.getSheets().some(s => {
      const n = String(s.getName() || '').normalize('NFKC').replace(/\s+/g, '');
      return n === exactTargetWage;
    });
    const hasTargetFyWage = mirrorSs.getSheets().some(s => {
      const n = String(s.getName() || '').normalize('NFKC').replace(/\s+/g, '');
      return !/特別|医師|退避/.test(n) && n.includes('時給') && n.includes(fy);
    });

    mirrorSs.getSheets().forEach(sh => {
      const name = String(sh.getName() || '').trim();
      const norm = name.normalize('NFKC').replace(/\s+/g, '');

      if (norm === '拠点名' || norm === '拠点マスタ' || /^退避_/.test(norm)) return;

      if (name === 'シート1' && sh.getLastRow() === 0 && mirrorSs.getSheets().length > 1) {
        try { mirrorSs.deleteSheet(sh); } catch (e) {}
        return;
      }

      if (/特別時給|\(新規\)/.test(norm)) {
        if (mirrorSs.getSheets().length > 1) {
          try { mirrorSs.deleteSheet(sh); } catch (e) {}
        }
        return;
      }

      // 年号を含む時給シートのうち、今回の対象期（または対象年度）以外の古い時給シートを動的に削除
      if (norm.includes('時給') && /\d{4}/.test(norm)) {
        const shouldRemove = hasExactTargetWage
          ? (norm !== exactTargetWage)
          : (hasTargetFyWage && !norm.includes(fy));
        if (shouldRemove && mirrorSs.getSheets().length > 1) {
          try { mirrorSs.deleteSheet(sh); } catch (e) {}
        }
      }
    });
  }

  return Object.freeze({
    getConfiguredMirrorUrl,
    ensureUnifiedMirrorSpreadsheet,
    normalizeLegacyAreaDoctorTabs,
    bindSettingsToMirror,
    writePlainSheet,
    archiveAndWriteDoctorSheets,
    archiveAndWriteAreaDoctorSheets,
    cleanupUnrelatedMirrorSheets,
    cleanupDefaultBlankSheet: cleanupUnrelatedMirrorSheets
  });
})();