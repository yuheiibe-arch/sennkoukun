/**
 * 役割: 結果メール送信対象の抽出、中継API通信（下書き有無混在バッチ対応）、下書き一括作成、一括送信・ステータス更新
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 12_Repo_DoctorEmpType.gs, 30_Svc_Slots.gs, 30a_Svc_Mail_Compose.gs
 */
const SvcMail = (() => {
  const PROP_RELAY_SECRET = 'CAPS_MAIL_RELAY_SECRET';
  const DEFAULT_CC = 'doctor-support@caps365.jp';

  function composeMod() {
    if (typeof SvcMailCompose === 'undefined') {
      throw new Error('30a_Svc_Mail_Compose.gs が見つかりません。ファイルを作成して保存してください。');
    }
    return SvcMailCompose;
  }

  function getRelaySecret() {
    return UtilText.cleanText(PropertiesService.getScriptProperties().getProperty(PROP_RELAY_SECRET));
  }

  function setRelaySecret(secretStr) {
    const clean = UtilText.cleanText(secretStr);
    if (!clean || clean.length < 16) throw new Error('秘密鍵は16文字以上のランダム文字列を設定してください。');
    PropertiesService.getScriptProperties().setProperty(PROP_RELAY_SECRET, clean);
  }

  function hasRelayConfig(relayUrl) {
    return Boolean(relayUrl && getRelaySecret());
  }

  function getPendingMailTargets(staffNameOpt) {
    const ctx = SvcSlots.getCurrentContext();
    const cm = composeMod();
    const staffList = cm.getActiveStaffList(ctx.ss);
    const staffName = UtilText.cleanText(staffNameOpt) || staffList[0];

    let mirrorLookup = null;
    try {
      if (typeof RepoDoctorEmpType !== 'undefined') {
        RepoDoctorEmpType.syncInvitedEmpTypes(ctx.ss, ctx.period, false);
        mirrorLookup = RepoDoctorEmpType.buildMirrorEmpTypeLookup(ctx.period, ctx.ss);
      }
    } catch (e) {}

    const invitedMap = {};
    RepoEntry.getInvitedDoctors(ctx.ss).forEach(d => {
      invitedMap[d.licenseNo] = d;
      if (typeof RepoDoctorEmpType !== 'undefined') {
        const norm = RepoDoctorEmpType.normalizeLic(d.licenseNo);
        if (norm) invitedMap[norm] = d;
      }
    });

    const entries = RepoEntry.getAllEntries(ctx.ss).filter(e =>
      e.ymd >= ctx.period.startYmd && e.ymd <= ctx.period.endYmd &&
      (e.status === '確定' || e.status === '見送り') && e.mailStatus !== '送信済'
    );
    const byDoc = {};
    entries.forEach(e => {
      if (!byDoc[e.licenseNo]) byDoc[e.licenseNo] = [];
      byDoc[e.licenseNo].push(e);
    });

    const packages = Object.keys(byDoc).map(lic => {
      const list = byDoc[lic];
      const norm = (typeof RepoDoctorEmpType !== 'undefined') ? RepoDoctorEmpType.normalizeLic(lic) : lic;
      const inv = invitedMap[lic] || invitedMap[norm] || null;
      const docName = (inv && inv.name) || list[0].name;

      let empType = (inv && inv.empTypeRaw) ? inv.empTypeRaw : '';
      if (!empType && typeof RepoDoctorEmpType !== 'undefined' && mirrorLookup) {
        empType = RepoDoctorEmpType.detectEmpTypeFromMirror(lic, docName, mirrorLookup);
      }
      const isFullTime = empType ? (empType === '常勤') : list.every(e => e.wageDetail === '常勤追加応募');

      return cm.composeMailForDoctor({
        licenseNo: lic,
        name: docName,
        email: (inv && inv.email) || list[0].email,
        empType: empType || (isFullTime ? '常勤' : 'スポット'),
        isFullTime
      }, list, ctx.period, ctx.cfg, ctx.provRefMap, staffName);
    });

    const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
    return {
      period: ctx.period,
      staffList,
      selectedStaff: staffName,
      relayConfigured: hasRelayConfig(relayUrl),
      packages
    };
  }

  function callCapsRelayApi(action, dataObj, relayUrl) {
    const secret = getRelaySecret();
    const bodyPayload = JSON.stringify({ action, timestamp: Date.now(), nonce: Utilities.getUuid(), data: dataObj });
    const sigBytes = Utilities.computeHmacSha256Signature(bodyPayload, secret, Utilities.Charset.UTF_8);
    const signature = sigBytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');

    const resp = UrlFetchApp.fetch(relayUrl, {
      method: 'post',
      contentType: 'application/json; charset=utf-8',
      payload: JSON.stringify({ payload: bodyPayload, signature }),
      followRedirects: true,
      muteHttpExceptions: true
    });
    const code = resp.getResponseCode();
    const text = resp.getContentText('UTF-8');
    let parsed = null;
    try { parsed = JSON.parse(text); } catch (e) {}
    if (code !== 200 || !parsed || !parsed.ok) {
      throw new Error(`caps365メールAPI通信エラー: ${parsed && parsed.error ? parsed.error : `HTTP ${code}: ${text.slice(0, 180)}`}`);
    }
    return parsed;
  }

  function buildItemsFromInputOrTargets(itemsOpt, staffName) {
    const targetData = getPendingMailTargets(staffName);
    const pkgByLic = {};
    targetData.packages.forEach(p => { pkgByLic[String(p.licenseNo)] = p; });

    if (Array.isArray(itemsOpt) && itemsOpt.length > 0) {
      return itemsOpt.map(it => {
        const basePkg = pkgByLic[String(it.licenseNo)] || {};
        return {
          licenseNo: it.licenseNo || basePkg.licenseNo || '',
          name: it.name || basePkg.name || '',
          to: it.to || basePkg.to || '',
          subject: it.subject || basePkg.subject || '',
          body: it.body || basePkg.body || '',
          staffName: UtilText.cleanText(it.staffName) || staffName,
          replaceDraftId: it.replaceDraftId || basePkg.existingDraftId || '',
          entryIds: basePkg.entryIds || []
        };
      });
    }
    return targetData.packages.map(p => ({
      licenseNo: p.licenseNo, name: p.name, to: p.to, subject: p.subject, body: p.body,
      staffName, replaceDraftId: p.existingDraftId || '', entryIds: p.entryIds || []
    }));
  }

  function createDraftsViaCaps(staffNameOrItems, itemsOpt) {
    const isArrayFirst = Array.isArray(staffNameOrItems);
    const staffName = isArrayFirst ? '' : UtilText.cleanText(staffNameOrItems);
    const rawItems = isArrayFirst ? staffNameOrItems : itemsOpt;
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
      const items = buildItemsFromInputOrTargets(rawItems, staffName);
      if (items.length === 0) return { ok: true, count: 0, packages: [], message: '対象の下書きデータがありません。' };
      const missingMail = items.filter(p => !p.to);
      if (missingMail.length > 0) throw new Error(`メールアドレスが空欄の医師がいます: ${missingMail.map(p => p.name || p.licenseNo).join(', ')}`);

      const draftMap = {};
      if (hasRelayConfig(relayUrl)) {
        const apiRes = callCapsRelayApi('CREATE_DRAFTS', {
          items: items.map(p => ({ licenseNo: p.licenseNo, to: p.to, subject: p.subject, body: p.body, replaceDraftId: p.replaceDraftId }))
        }, relayUrl);
        (apiRes.results || []).forEach(r => { draftMap[String(r.licenseNo)] = r.draftId; });
      } else {
        items.forEach(p => {
          const draft = GmailApp.createDraft(p.to, p.subject, p.body, { cc: DEFAULT_CC });
          draftMap[String(p.licenseNo)] = draft.getId();
        });
      }

      const nowStr = UtilDate.nowTimestamp();
      const allEntries = RepoEntry.getAllEntries(ctx.ss);
      items.forEach(pkg => {
        const dId = draftMap[String(pkg.licenseNo)] || pkg.replaceDraftId || '';
        const idSet = new Set(pkg.entryIds || []);
        const opStaff = pkg.staffName || staffName;
        allEntries.forEach(e => {
          if ((idSet.has(e.entryId) || String(e.licenseNo) === String(pkg.licenseNo)) && (e.status === '確定' || e.status === '見送り')) {
            e.mailStatus = '下書き作成済';
            e.mailAt = nowStr;
            if (dId) e.draftId = dId;
            if (opStaff) e.staffName = opStaff;
          }
        });
      });
      RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      return { ok: true, count: items.length, staffName, packages: items };
    } finally { lock.releaseLock(); }
  }

  function sendApprovedDraftsViaCaps(staffNameOrItems, itemsOpt) {
    const isArrayFirst = Array.isArray(staffNameOrItems);
    const staffName = isArrayFirst ? '' : UtilText.cleanText(staffNameOrItems);
    const rawItems = isArrayFirst ? staffNameOrItems : itemsOpt;
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
      const allEntries = RepoEntry.getAllEntries(ctx.ss);
      const targetItems = buildItemsFromInputOrTargets(rawItems, staffName);
      if (targetItems.length === 0) throw new Error('送信対象の医師データがありません。');

      const missingMail = targetItems.filter(p => !p.to);
      if (missingMail.length > 0) throw new Error(`メールアドレスが空欄の医師がいます: ${missingMail.map(p => p.name || p.licenseNo).join(', ')}`);

      const targetLicSet = new Set(targetItems.map(t => String(t.licenseNo)).filter(Boolean));
      const staffByLic = {};
      targetItems.forEach(t => { if (t.staffName) staffByLic[String(t.licenseNo)] = t.staffName; });

      const draftEntries = allEntries.filter(e =>
        e.mailStatus === '下書き作成済' && e.draftId && (e.status === '確定' || e.status === '見送り') &&
        (targetLicSet.size === 0 || targetLicSet.has(String(e.licenseNo)))
      );

      const sentLicSet = new Set();
      const sentDraftSet = new Set();
      const failedList = [];

      if (hasRelayConfig(relayUrl)) {
        const draftedLics = new Set(draftEntries.map(e => String(e.licenseNo)));
        if (draftEntries.length > 0) {
          const uniqueDraftIds = [...new Set(draftEntries.map(e => e.draftId))];
          const apiRes = callCapsRelayApi('SEND_DRAFTS', { draftIds: uniqueDraftIds }, relayUrl);
          (apiRes.sentDraftIds || []).forEach(id => sentDraftSet.add(id));
          (apiRes.failed || []).forEach(f => failedList.push(f));
        }
        const undraftedItems = targetItems.filter(p => !draftedLics.has(String(p.licenseNo)));
        if (undraftedItems.length > 0) {
          const apiRes = callCapsRelayApi('SEND_DIRECT', {
            items: undraftedItems.map(p => ({ licenseNo: p.licenseNo, to: p.to, subject: p.subject, body: p.body }))
          }, relayUrl);
          const apiLics = (apiRes.sentLicenseNos || []).map(String);
          if (apiLics.length === 0 && (!apiRes.failed || apiRes.failed.length === 0)) {
            undraftedItems.forEach(p => sentLicSet.add(String(p.licenseNo)));
          } else {
            apiLics.forEach(l => sentLicSet.add(l));
          }
          (apiRes.failed || []).forEach(f => failedList.push(f));
        }
      } else {
        targetItems.forEach(p => {
          try {
            MailApp.sendEmail({ to: p.to, cc: DEFAULT_CC, subject: p.subject, body: p.body });
            sentLicSet.add(String(p.licenseNo));
          } catch (err) {
            failedList.push({ licenseNo: p.licenseNo, name: p.name, error: err && err.message ? err.message : String(err) });
          }
        });
        if (sentLicSet.size === 0 && failedList.length > 0) {
          throw new Error(failedList.map(f => `${f.name || f.licenseNo}: ${f.error}`).join(' / '));
        }
      }

      const nowStr = UtilDate.nowTimestamp();
      let updatedRows = 0;
      allEntries.forEach(e => {
        const matchDraft = sentDraftSet.size > 0 && e.mailStatus === '下書き作成済' && sentDraftSet.has(e.draftId);
        const matchDirect = sentLicSet.size > 0 && sentLicSet.has(String(e.licenseNo)) && (e.status === '確定' || e.status === '見送り');
        if (matchDraft || matchDirect) {
          e.mailStatus = '送信済';
          e.mailAt = nowStr;
          const opStaff = staffByLic[String(e.licenseNo)] || staffName;
          if (opStaff) e.staffName = opStaff;
          updatedRows++;
        }
      });
      RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      return {
        ok: true,
        sentMailCount: sentDraftSet.size + sentLicSet.size,
        updatedEntryCount: updatedRows,
        failed: failedList
      };
    } finally { lock.releaseLock(); }
  }

  return Object.freeze({ setRelaySecret, getPendingMailTargets, createDraftsViaCaps, sendApprovedDraftsViaCaps });
})();