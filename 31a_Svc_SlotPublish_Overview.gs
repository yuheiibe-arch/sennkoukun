/**
 * 役割: 「募集枠・公開除外設定」画面向けの参照シート名解決・ミラー紐づけ保証・関西/関東別ステータス集計
 * 依存: 00_Config.gs, 01_Util_Text.gs, 02_SheetResolver.gs, 10_Repo_*.gs,
 *       15_Repo_SlotExclusions.gs, 20_Domain_Overlap.gs, 30_Svc_Slots.gs, 43_DocSync_Mirror.gs
 */
const SvcSlotPublishOverview = (() => {
  function resolveSheetsLabelForUrl(url, period) {
    const out = {};
    ['DOCTOR_FULLTIME', 'DOCTOR_PARTTIME'].forEach(kind => {
      const r = SheetResolver.resolvePeriodMaster(
        url, kind, period.fiscalYear, period.term, Config.EXTERNAL_SCHEMA.DOCTOR_INFO
      );
      out[kind] = r.ok ? r.sheetName : `未取込（${r.reason}）`;
    });
    return out;
  }

  function ensureMirrorReadyQuiet(ss) {
    try {
      if (typeof DocSyncMirror !== 'undefined') {
        DocSyncMirror.bindSettingsToMirror(ss, DocSyncMirror.getConfiguredMirrorUrl());
      }
    } catch (e) {}
  }

  function createEmptyAreaBucket(area, areaState) {
    const st = areaState || {};
    const dl = st.deadline || {};
    return {
      area,
      isPublished: Boolean(st.isAreaPublished),
      isPreparing: Boolean(st.isPreparing),
      stopAccept: Boolean(st.stopAccept),
      deadlineShort: dl.hasDeadline ? dl.shortLabel : '',
      remainText: dl.remainText || '',
      boardTotalSlots: 0,
      boardOpenSlots: 0,
      boardConfirmedSlots: 0,
      exclusionCount: 0,
      entryCount: 0,
      applicantCount: 0,
      pendingCount: 0,
      confirmedCount: 0,
      conflictCount: 0
    };
  }

  /** 関西・関東それぞれの公開状態・公開募集枠数・除外数・応募数・未処理・重複（競合）数を集計する */
  function buildAreaOverview(ss, ctx) {
    const period = ctx.period;
    const termLabel = `${period.fiscalYear}年度${period.term}`;
    const summary = {
      '関西': createEmptyAreaBucket('関西', ctx.areaStates && ctx.areaStates['関西']),
      '関東': createEmptyAreaBucket('関東', ctx.areaStates && ctx.areaStates['関東'])
    };

    const boardName = (typeof RepoRecruitmentBoard !== 'undefined' && RepoRecruitmentBoard.BOARD_SHEET_NAME) || '募集枠一覧';
    const bSh = ss.getSheetByName(boardName);
    if (bSh && bSh.getLastRow() >= 2) {
      const bHeaders = bSh.getRange(1, 1, 1, bSh.getLastColumn()).getDisplayValues()[0].map(UtilText.cleanText);
      const iTerm = bHeaders.indexOf('対象期');
      const iArea = bHeaders.indexOf('エリア');
      const iStatus = bHeaders.indexOf('枠ステータス');
      if (iArea >= 0) {
        const bVals = bSh.getRange(2, 1, bSh.getLastRow() - 1, bSh.getLastColumn()).getDisplayValues();
        bVals.forEach(r => {
          const rTerm = iTerm >= 0 ? UtilText.cleanText(r[iTerm]) : '';
          if (rTerm && rTerm !== termLabel) return;
          const ar = SvcSlots.normalizeDoctorArea(r[iArea]);
          if (!summary[ar]) return;
          const st = iStatus >= 0 ? UtilText.cleanText(r[iStatus]) : '募集中';
          summary[ar].boardTotalSlots++;
          if (st === '確定済' || st === '確定') summary[ar].boardConfirmedSlots++;
          else summary[ar].boardOpenSlots++;
        });
      }
    }

    RepoSlotExclusions.loadExclusionRules(ss).forEach(r => {
      if (!r.enabled) return;
      const ar = SvcSlots.normalizeDoctorArea(r.area);
      if (summary[ar]) summary[ar].exclusionCount++;
    });

    const baseAreaByKey = {};
    try {
      const bInfo = RepoMaster.loadBases(ss);
      (bInfo.bases || []).forEach(b => { baseAreaByKey[b.baseKey] = b.area; });
    } catch (e) {}

    const rawEntries = RepoEntry.getAllEntries(ss).filter(e =>
      e.status !== '取り下げ' && e.ymd >= period.startYmd && e.ymd <= period.endYmd
    );
    const evaluated = DomainOverlap.evaluateEntries(rawEntries, [], period, ctx.monthlyLimit).entries;
    const docSets = { '関西': new Set(), '関東': new Set() };

    evaluated.forEach(e => {
      const ar = SvcSlots.normalizeDoctorArea(e.area) || baseAreaByKey[e.baseKey] || '関東';
      const bucket = summary[ar];
      if (!bucket) return;
      if (e.status !== '見送り') {
        bucket.entryCount++;
        const docKey = String(e.licenseNo || e.name || '').trim();
        if (docKey) docSets[ar].add(docKey);
      }
      if (e.status === '未処理') bucket.pendingCount++;
      else if (e.status === '確定') bucket.confirmedCount++;
      if (e.hasOverlap && (e.status === '未処理' || e.status === '確定')) {
        bucket.conflictCount++;
      }
    });

    summary['関西'].applicantCount = docSets['関西'].size;
    summary['関東'].applicantCount = docSets['関東'].size;
    return summary;
  }

  return Object.freeze({
    resolveSheetsLabelForUrl,
    ensureMirrorReadyQuiet,
    buildAreaOverview
  });
})();