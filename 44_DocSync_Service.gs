/**
 * 役割: mnysへの同期リクエスト送信と、最新リクエスト送信時刻以降の最新1件RESPONSEの自動取込・ミラー反映・募集枠再計算
 * 依存: 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 10_Repo_RecruitmentBoard.gs,
 *       15_Repo_SlotExclusions.gs, 30_Svc_Slots.gs, 42_DocSync_Crypto.gs, 43_DocSync_Mirror.gs
 */
const SvcDoctorInfoSync = (() => {
  const AUTO_TRIGGER_FN = 'trigger_autoPullDoctorInfoSync';
  const PROP_MAIN_SS_ID = 'DOC_SYNC_MAIN_SS_ID_V1';
  const PROP_LAST_REQ_AT_MS = 'DOC_SYNC_LAST_REQ_AT_MS_V1';
  const PROP_LAST_REQ_SCOPE = 'DOC_SYNC_LAST_REQ_SCOPE_V1';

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
      Logger.log('自動取込トリガー起動スキップ: ' + e.message);
      return false;
    }
  }

  function clearAutoPullTriggers() {
    try {
      ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getHandlerFunction() === AUTO_TRIGGER_FN) ScriptApp.deleteTrigger(t);
      });
    } catch (e) {}
  }

  function sendUpdateRequest(optionsOpt) {
    const opts = optionsOpt || {};
    const mainSs = getMainSpreadsheet();
    DocSyncMirror.bindSettingsToMirror(mainSs, opts.mirrorUrl || DocSyncMirror.getConfiguredMirrorUrl());

    const ctx = SvcSlots.getCurrentContext(mainSs);
    const boardScope = RepoSlotExclusions.normalizeScope(opts.scopeArea || 'すべて');
    const sourceType = (opts.sourceType === 'migration' || opts.sourceType === 'production') ? opts.sourceType : '';
    const fiscalYear = Number(opts.fiscalYear) || ctx.period.fiscalYear;
    const term = UtilText.cleanText(opts.term) || ctx.period.term;

    const nowMs = Date.now();
    const requestId = `REQ-${Utilities.formatDate(new Date(nowMs), 'Asia/Tokyo', 'MMddHHmmss')}-${Utilities.getUuid().slice(0, 4)}`;
    const reqPayload = {
      requestId,
      action: 'REQUEST_DOCTOR_INFO',
      includeMasters: true,
      includeClosedDays: true,
      scopeArea: 'すべて',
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
      body: `先行応募システム同期リクエスト（${fiscalYear}年度${term} / ${sourceType || 'auto'}）`,
      attachments: [blob]
    });

    const props = PropertiesService.getScriptProperties();
    props.setProperty(PROP_LAST_REQ_AT_MS, String(nowMs));
    props.setProperty(PROP_LAST_REQ_SCOPE, boardScope);

    DocSyncCrypto.writeJsonProp(DocSyncCrypto.PROPS.PENDING_REQS, [{
      requestId,
      scopeArea: boardScope,
      sourceType: sourceType || 'auto',
      fiscalYear,
      term,
      requestedAt: reqPayload.requestedAt,
      requestedAtMs: nowMs
    }]);

    ensureFastAutoPullTrigger();

    const statusObj = {
      state: 'REQUESTED',
      requestId,
      scopeArea: boardScope,
      sourceType: sourceType || 'auto',
      periodLabel: `${fiscalYear}年度${term}`,
      updatedAt: reqPayload.requestedAt,
      message: `mnysへ最新データ（${fiscalYear}年度${term}）を請求中...`
    };
    DocSyncCrypto.writeJsonProp(DocSyncCrypto.PROPS.LAST_STATUS, statusObj);
    RepoEntry.appendAccessLog('ADMIN_SYNC', '-', 'mnys同期請求', '送信完了', `${requestId} (${fiscalYear}${term}/${sourceType || 'auto'})`, mainSs);

    return { ok: true, ...statusObj };
  }

  function pullAndApplyLatestResponses(mirrorUrlOpt) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) {
      return { ok: false, busy: true, appliedCount: 0, message: '同期処理を実行中です...' };
    }

    try {
      const mainSs = getMainSpreadsheet();
      const props = PropertiesService.getScriptProperties();
      const P = DocSyncCrypto.PROPS;
      const appliedIds = new Set(DocSyncCrypto.readJsonProp(P.APPLIED_REQS, []));
      const pendings = DocSyncCrypto.readJsonProp(P.PENDING_REQS, []);

      const lastReqAtMs = Number(props.getProperty(PROP_LAST_REQ_AT_MS) || 0);
      const minRecvMs = lastReqAtMs > 0 ? (lastReqAtMs - 5000) : 0;

      const threads = GmailApp.search(`subject:"${DocSyncCrypto.SUBJECT_PREFIX} RESPONSE" newer_than:2d`, 0, 10);
      const candidates = [];

      threads.forEach(th => {
        th.getMessages().forEach(msg => {
          if (msg.isInTrash()) return;
          const subj = String(msg.getSubject() || '');
          if (subj.indexOf(`${DocSyncCrypto.SUBJECT_PREFIX} RESPONSE`) === -1) return;
          const msgMs = msg.getDate().getTime();
          if (minRecvMs > 0 && msgMs < minRecvMs) return;

          const atts = msg.getAttachments();
          if (!atts || atts.length === 0) return;
          try {
            const data = DocSyncCrypto.unpackEncrypted(atts[0].getDataAsString('UTF-8'));
            if (data && data.ok && data.requestId && !appliedIds.has(data.requestId)) {
              candidates.push({ msg, msgMs, data });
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
            ? 'mnys側からの暗号化データ返信を待機しています...'
            : '未反映の新しい同期データはありません。'
        };
      }

      candidates.sort((a, b) => b.msgMs - a.msgMs);
      const { data } = candidates[0];

      const ctx = SvcSlots.getCurrentContext(mainSs);
      const targetFy = String(data.fiscalYear || ctx.period.fiscalYear);
      const targetTerm = String(data.term || ctx.period.term);

      const { ss: mirrorSs } = DocSyncMirror.ensureUnifiedMirrorSpreadsheet(mainSs, mirrorUrlOpt);
      const boardScope = RepoSlotExclusions.normalizeScope(props.getProperty(PROP_LAST_REQ_SCOPE) || data.scopeArea || 'すべて');
      let masterCount = 0;
      let closedCount = 0;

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

      const writeRes = DocSyncMirror.archiveAndWriteDoctorSheets(mirrorSs, data.sheets || []);
      DocSyncMirror.cleanupUnrelatedMirrorSheets(mirrorSs, targetFy, targetTerm);
      const bindInfo = DocSyncMirror.bindSettingsToMirror(mainSs, `https://docs.google.com/spreadsheets/d/${mirrorSs.getId()}/edit`);

      let cacheCards = 0;
      let boardSlots = 0;
      let rebuildWarn = '';
      try {
        const cacheRes = SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
        const boardRes = RepoRecruitmentBoard.generateRecruitmentBoard(mainSs, { scopeArea: boardScope });
        cacheCards = cacheRes.totalCards;
        boardSlots = boardRes.slotCount;
      } catch (rebuildErr) {
        rebuildWarn = `（※再計算注意: ${rebuildErr.message}）`;
      }

      appliedIds.add(data.requestId);
      candidates.forEach(c => { try { c.msg.markRead(); } catch (e) {} });

      DocSyncCrypto.writeJsonProp(P.APPLIED_REQS, Array.from(appliedIds).slice(-100));
      DocSyncCrypto.writeJsonProp(P.PENDING_REQS, []);
      clearAutoPullTriggers();

      const origNames = (data.sheets || []).map(s => s.origSheetName || s.sheetName).join('・') || 'なし';
      const nowStr = UtilDate.nowTimestamp();
      const summaryText = `最新データ反映完了（${nowStr} ／ 取得元: ${origNames} ／ 時給:${masterCount}枚 ／ 休館日:${closedCount}件 ／ 募集枠一覧:${boardSlots}枠）${rebuildWarn}`;

      const statusObj = {
        state: 'APPLIED',
        requestId: data.requestId,
        scopeArea: boardScope,
        sourceSheets: origNames,
        writtenSheets: writeRes.writtenNames,
        mirrorUrl: bindInfo.mirrorUrl,
        updatedAt: nowStr,
        message: summaryText
      };
      DocSyncCrypto.writeJsonProp(P.LAST_STATUS, statusObj);
      RepoEntry.appendAccessLog('ADMIN_SYNC', '-', 'ミラー最新取込・枠反映', '成功', `${data.requestId}: ${summaryText}`, mainSs);

      return {
        ok: true,
        appliedCount: 1,
        pendingCount: 0,
        latest: {
          requestId: data.requestId,
          scopeArea: boardScope,
          sourceSheets: origNames,
          writtenSheets: writeRes.writtenNames,
          totalCards: cacheCards,
          boardSlots,
          summaryText
        },
        mirrorUrl: bindInfo.mirrorUrl,
        status: statusObj,
        message: summaryText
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

function trigger_autoPullDoctorInfoSync() {
  SvcDoctorInfoSync.pullAndApplyLatestResponses();
}

function setup_capsAutoPullTrigger() {
  const res = SvcDoctorInfoSync.setupAutoPullTrigger();
  Logger.log('自動取込トリガー設定結果: %s', JSON.stringify(res));
}