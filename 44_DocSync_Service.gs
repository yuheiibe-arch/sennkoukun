/**
 * 役割: mnysへの同期リクエスト送信と、返信メール到着後の自動取込・ミラー反映・最新募集枠作成までの完全自動制御
 * 依存: 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 10_Repo_RecruitmentBoard.gs,
 *       15_Repo_SlotExclusions.gs, 30_Svc_Slots.gs, 42_DocSync_Crypto.gs, 43_DocSync_Mirror.gs
 */
const SvcDoctorInfoSync = (() => {
  const AUTO_TRIGGER_FN = 'trigger_autoPullDoctorInfoSync';
  const PROP_MAIN_SS_ID = 'DOC_SYNC_MAIN_SS_ID_V1';

  function getMainSpreadsheet() {
    try {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (active) {
        PropertiesService.getScriptProperties().setProperty(PROP_MAIN_SS_ID, active.getId());
        return active;
      }
    } catch (e) {}
    const savedId = PropertiesService.getScriptProperties().getProperty(PROP_MAIN_SS_ID);
    if (savedId) return SpreadsheetApp.openById(savedId);
    throw new Error('本体スプレッドシートを特定できません。一度スプレッドシート画面から実行してください。');
  }

  function ensureFastAutoPullTrigger() {
    try {
      const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === AUTO_TRIGGER_FN);
      if (!exists) {
        ScriptApp.newTrigger(AUTO_TRIGGER_FN).timeBased().everyMinutes(1).create();
      }
      return true;
    } catch (e) {
      Logger.log('自動取込トリガー起動スキップ（権限未承認等）: ' + e.message);
      return false;
    }
  }

  function clearAutoPullTriggers() {
    try {
      ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getHandlerFunction() === AUTO_TRIGGER_FN) {
          ScriptApp.deleteTrigger(t);
        }
      });
    } catch (e) {}
  }

  function sendUpdateRequest(optionsOpt) {
    const opts = optionsOpt || {};
    const mainSs = getMainSpreadsheet();
    if (opts.mirrorUrl) {
      DocSyncMirror.bindSettingsToMirror(mainSs, opts.mirrorUrl);
    }

    const ctx = SvcSlots.getCurrentContext(mainSs);
    const scopeArea = RepoSlotExclusions.normalizeScope(opts.scopeArea || 'すべて');
    const sourceType = (opts.sourceType === 'migration' || opts.sourceType === 'production') ? opts.sourceType : '';
    const fiscalYear = Number(opts.fiscalYear) || ctx.period.fiscalYear;
    const term = UtilText.cleanText(opts.term) || ctx.period.term;

    const requestId = `REQ-${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MMddHHmmss')}-${Utilities.getUuid().slice(0, 4)}`;
    const reqPayload = {
      requestId,
      action: 'REQUEST_DOCTOR_INFO',
      includeMasters: true,
      includeClosedDays: true,
      scopeArea,
      sourceType,
      fiscalYear,
      term,
      requestedAt: UtilDate.nowTimestamp()
    };

    const packed = DocSyncCrypto.packEncrypted(reqPayload);
    const blob = Utilities.newBlob(packed, 'application/json', `sync_req_${requestId}.enc.json`);

    MailApp.sendEmail({
      to: DocSyncCrypto.getMnysEmail(),
      subject: `${DocSyncCrypto.SUBJECT_PREFIX} REQUEST ${requestId}`,
      body: `先行応募システムからの同期リクエスト（${scopeArea} / ${fiscalYear}年度${term} / ${sourceType || 'auto'}）`,
      attachments: [blob]
    });

    const pendings = DocSyncCrypto.readJsonProp(DocSyncCrypto.PROPS.PENDING_REQS, []);
    pendings.push({
      requestId,
      scopeArea,
      sourceType: sourceType || 'auto',
      fiscalYear,
      term,
      requestedAt: reqPayload.requestedAt,
      requestedAtMs: Date.now()
    });
    DocSyncCrypto.writeJsonProp(DocSyncCrypto.PROPS.PENDING_REQS, pendings.slice(-20));

    const triggerOk = ensureFastAutoPullTrigger();

    const statusObj = {
      state: 'REQUESTED',
      requestId,
      scopeArea,
      sourceType: sourceType || 'auto',
      periodLabel: `${fiscalYear}年度${term}`,
      updatedAt: reqPayload.requestedAt,
      message: triggerOk
        ? `${scopeArea}の最新データをmnysへ請求しました（ID: ${requestId}）。約1〜2分で自動取込・アーカイブ・募集枠反映まで自動完了します。`
        : `${scopeArea}の最新データをmnysへ請求しました（ID: ${requestId}）。約1分後に「② 今すぐ受信確認・反映」を押すか、GASで setup_capsAutoPullTrigger を実行してください。`
    };
    DocSyncCrypto.writeJsonProp(DocSyncCrypto.PROPS.LAST_STATUS, statusObj);
    RepoEntry.appendAccessLog('ADMIN_SYNC', '-', 'mnys同期請求', '送信完了', `${requestId} (${scopeArea}/${sourceType || 'auto'})`, mainSs);

    return { ok: true, ...statusObj };
  }

  function pullAndApplyLatestResponses(mirrorUrlOpt) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) {
      return { ok: false, appliedCount: 0, message: '別の同期処理が実行中です。数秒後にお試しください。' };
    }

    try {
      const mainSs = getMainSpreadsheet();
      const P = DocSyncCrypto.PROPS;
      const appliedIds = new Set(DocSyncCrypto.readJsonProp(P.APPLIED_REQS, []));
      const pendings = DocSyncCrypto.readJsonProp(P.PENDING_REQS, []);

      const threads = GmailApp.search(`subject:"${DocSyncCrypto.SUBJECT_PREFIX} RESPONSE" newer_than:3d`, 0, 10);
      const candidates = [];

      threads.forEach(th => {
        th.getMessages().forEach(msg => {
          if (msg.isInTrash()) return;
          const subj = String(msg.getSubject() || '');
          if (subj.indexOf(`${DocSyncCrypto.SUBJECT_PREFIX} RESPONSE`) === -1) return;
          const atts = msg.getAttachments();
          if (!atts || atts.length === 0) return;
          try {
            const data = DocSyncCrypto.unpackEncrypted(atts[0].getDataAsString('UTF-8'));
            if (data && data.ok && data.requestId && !appliedIds.has(data.requestId)) {
              candidates.push({ msg, data });
            }
          } catch (e) {}
        });
      });

      if (candidates.length === 0) {
        const activePendings = pendings.filter(p => !p.requestedAtMs || (Date.now() - p.requestedAtMs) < 60 * 60 * 1000);
        DocSyncCrypto.writeJsonProp(P.PENDING_REQS, activePendings);
        if (activePendings.length === 0) clearAutoPullTriggers();

        return {
          ok: true,
          appliedCount: 0,
          pendingCount: activePendings.length,
          status: DocSyncCrypto.readJsonProp(P.LAST_STATUS, null),
          message: activePendings.length > 0
            ? 'mnys側からの返信メール待機中です（到着次第、自動でミラー取込と募集枠反映が行われます）。'
            : '未反映の新しい同期メールはありません（すべて反映済みです）。'
        };
      }

      const { ss: mirrorSs, autoCreated } = DocSyncMirror.ensureUnifiedMirrorSpreadsheet(mainSs, mirrorUrlOpt);
      const results = [];

      candidates.forEach(({ msg, data }) => {
        const scope = RepoSlotExclusions.normalizeScope(data.scopeArea || 'すべて');
        const targetAreas = scope === 'すべて' ? ['関西', '関東'] : [scope];
        const archivedAll = [];
        let masterCount = 0;
        let closedCount = 0;

        // ミラーの「拠点名」「拠点マスタ」は絶対に上書きしない
        (data.masterSheets || []).forEach(ms => {
          const normName = String(ms.sheetName || '').normalize('NFKC').replace(/\s+/g, '');
          if (normName === '拠点名' || normName === '拠点マスタ') return;
          if (DocSyncMirror.writePlainSheet(mirrorSs, ms.sheetName, ms.values)) masterCount++;
        });

        if (data.closedDays && Array.isArray(data.closedDays.values) && data.closedDays.values.length > 0) {
          if (DocSyncMirror.writePlainSheet(mirrorSs, '休館日', data.closedDays.values)) {
            closedCount = Math.max(0, data.closedDays.values.length - 1);
          }
        }

        targetAreas.forEach(area => {
          const archRes = DocSyncMirror.archiveAndWriteAreaDoctorSheets(mirrorSs, area, data.sheets || []);
          archRes.archivedNames.forEach(n => archivedAll.push(n));
        });

        DocSyncMirror.cleanupDefaultBlankSheet(mirrorSs);
        const bindInfo = DocSyncMirror.bindSettingsToMirror(mainSs, `https://docs.google.com/spreadsheets/d/${mirrorSs.getId()}/edit`);

        let cacheCards = 0;
        let boardSlots = 0;
        let boardPreserved = 0;
        let rebuildWarn = '';
        try {
          const cacheRes = SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
          const boardRes = RepoRecruitmentBoard.generateRecruitmentBoard(mainSs, { scopeArea: scope });
          cacheCards = cacheRes.totalCards;
          boardSlots = boardRes.slotCount;
          boardPreserved = boardRes.preservedCount;
        } catch (rebuildErr) {
          rebuildWarn = `（※再計算注意: ${rebuildErr.message}）`;
        }

        appliedIds.add(data.requestId);
        msg.markRead();

        const createdNote = autoCreated ? `［※CAPS側に「${bindInfo.mirrorTitle}」を自動作成］ ` : '';
        const summaryText = `${createdNote}「${bindInfo.mirrorTitle}」へ${scope}データを自動反映完了（医師:${(data.sheets || []).length}枚 / 時給:${masterCount}枚 / 休館日:${closedCount}件 / 退避:${archivedAll.length}件 / 募集枠:${boardSlots}枠［保護:${boardPreserved}枠］）${rebuildWarn}`;

        results.push({
          requestId: data.requestId,
          scopeArea: scope,
          mirrorUrl: bindInfo.mirrorUrl,
          totalCards: cacheCards,
          summaryText
        });

        RepoEntry.appendAccessLog('ADMIN_SYNC', '-', 'ミラー自動取込・枠反映', '成功', `${data.requestId}: ${summaryText}`, mainSs);
      });

      DocSyncCrypto.writeJsonProp(P.APPLIED_REQS, Array.from(appliedIds).slice(-100));
      const remainingPendings = pendings.filter(p => !appliedIds.has(p.requestId));
      DocSyncCrypto.writeJsonProp(P.PENDING_REQS, remainingPendings);
      if (remainingPendings.length === 0) {
        clearAutoPullTriggers();
      }

      const latest = results[results.length - 1];
      const statusObj = {
        state: 'APPLIED',
        requestId: latest.requestId,
        scopeArea: latest.scopeArea,
        mirrorUrl: latest.mirrorUrl,
        updatedAt: UtilDate.nowTimestamp(),
        message: latest.summaryText
      };
      DocSyncCrypto.writeJsonProp(P.LAST_STATUS, statusObj);

      return {
        ok: true,
        appliedCount: results.length,
        pendingCount: remainingPendings.length,
        latest,
        mirrorUrl: latest.mirrorUrl,
        status: statusObj,
        message: latest.summaryText
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function applyMirrorUrlToSettingsOnly(mirrorUrlInput) {
    return DocSyncMirror.bindSettingsToMirror(getMainSpreadsheet(), mirrorUrlInput);
  }

  function getSyncStatus() {
    return {
      ok: true,
      mnysEmail: DocSyncCrypto.getMnysEmail(),
      mirrorUrl: DocSyncMirror.getConfiguredMirrorUrl(),
      pendingRequests: DocSyncCrypto.readJsonProp(DocSyncCrypto.PROPS.PENDING_REQS, []),
      lastStatus: DocSyncCrypto.readJsonProp(DocSyncCrypto.PROPS.LAST_STATUS, null)
    };
  }

  function setupAutoPullTrigger() {
    clearAutoPullTriggers();
    const ok = ensureFastAutoPullTrigger();
    return { ok };
  }

  return Object.freeze({
    sendUpdateRequest,
    pullAndApplyLatestResponses,
    applyMirrorUrlToSettingsOnly,
    getSyncStatus,
    setupAutoPullTrigger
  });
})();

/** 自動取込トリガーから呼ばれるグローバル関数 */
function trigger_autoPullDoctorInfoSync() {
  SvcDoctorInfoSync.pullAndApplyLatestResponses();
}

/** 初回の権限承認用（エディタから1回手動実行して script.scriptapp 権限を許可） */
function setup_capsAutoPullTrigger() {
  const res = SvcDoctorInfoSync.setupAutoPullTrigger();
  Logger.log('自動取込トリガー設定結果: %s', JSON.stringify(res));
}