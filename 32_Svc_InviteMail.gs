/**
 * 役割: 招待医師向けの先行応募案内メール送信・招待日記録・二重送信防止ロック＆再送用ロック解除サービス
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 10_Repo_Doctor.gs, 30_Svc_Slots.gs, 41_AdminWeb.gs
 */
const SvcInviteMail = (() => {
  const DEFAULT_CC = (Config.RULES && Config.RULES.FIXED_CC_EMAIL) || 'doctor-support@caps365.jp';
  const PROP_RELAY_SECRET = 'CAPS_MAIL_RELAY_SECRET';

  function getRelaySecret() {
    return UtilText.cleanText(PropertiesService.getScriptProperties().getProperty(PROP_RELAY_SECRET));
  }

  function callRelaySendDirect(items, relayUrl) {
    const secret = getRelaySecret();
    const bodyPayload = JSON.stringify({
      action: 'SEND_DIRECT',
      timestamp: Date.now(),
      nonce: Utilities.getUuid(),
      data: { items }
    });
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
      throw new Error(`メール中継APIエラー: ${parsed && parsed.error ? parsed.error : `HTTP ${code}`}`);
    }
    return parsed;
  }

  /** 招待医師リストの空欄氏名・メールを医師マスタから補完して返す */
  function getEnrichedInvitedDoctors(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const list = RepoEntry.getInvitedDoctors(ss);
    const needMaster = list.some(d => !d.email || !d.name);
    if (!needMaster) return list;

    try {
      const { map } = RepoDoctor.loadDoctorMasterMap(ss);
      list.forEach(d => {
        const hit = map[d.licenseNo];
        if (!hit) return;
        if (!d.name && hit.name) d.name = hit.name;
        if (!d.email && hit.email) d.email = hit.email;
      });
    } catch (e) {}
    return list;
  }

  /**
   * 指定された招待医師リストへ案内メールを送信し、「招待日」と「案内送信状態（送信済ロック）」を記録する
   * items: [{ licenseNo, name, to, subject, body, forceResend }]
   */
  function sendInviteMails(itemsInput) {
    const rawItems = Array.isArray(itemsInput) ? itemsInput : [];
    if (rawItems.length === 0) {
      throw new Error('案内メールを送信する医師が選択されていません。');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
      const useRelay = Boolean(relayUrl && getRelaySecret());

      const invitedList = getEnrichedInvitedDoctors(ctx.ss);
      const invByLic = {};
      invitedList.forEach(d => { invByLic[String(d.licenseNo)] = d; });

      const validTargets = [];
      const skippedLocked = [];

      rawItems.forEach(it => {
        const lic = UtilText.cleanText(it && it.licenseNo);
        if (!lic) return;
        const doc = invByLic[lic];
        if (doc && doc.inviteSentLocked && !it.forceResend) {
          skippedLocked.push(doc.name || lic);
          return;
        }
        const toAddr = UtilText.cleanText((it && it.to) || (doc && doc.email));
        const subj = UtilText.cleanText(it && it.subject);
        const body = String((it && it.body) || '').trim();
        if (!toAddr) {
          throw new Error(`${(doc && doc.name) || lic} 先生のメールアドレスが未登録です。`);
        }
        if (!subj || !body) {
          throw new Error(`${(doc && doc.name) || lic} 先生の件名または本文が空です。`);
        }
        validTargets.push({
          licenseNo: lic,
          name: (doc && doc.name) || UtilText.cleanText(it.name) || lic,
          to: toAddr,
          subject: subj,
          body
        });
      });

      if (validTargets.length === 0) {
        throw new Error(
          skippedLocked.length > 0
            ? `選択された医師（${skippedLocked.join('、')}）はすでに案内メール送信済ロック中です。再送する場合は先に「ロック解除」を行ってください。`
            : '送信可能な対象医師がありません。'
        );
      }

      const sentLics = [];
      const failed = [];

      if (useRelay) {
        const apiRes = callRelaySendDirect(validTargets, relayUrl);
        const apiSent = Array.isArray(apiRes.sentLicenseNos) && apiRes.sentLicenseNos.length > 0
          ? new Set(apiRes.sentLicenseNos.map(String))
          : new Set(validTargets.map(t => t.licenseNo));
        validTargets.forEach(t => {
          if (apiSent.has(t.licenseNo)) sentLics.push(t.licenseNo);
        });
        (apiRes.failed || []).forEach(f => failed.push(f));
      } else {
        validTargets.forEach(t => {
          try {
            MailApp.sendEmail({
              to: t.to,
              cc: DEFAULT_CC,
              subject: t.subject,
              body: t.body
            });
            sentLics.push(t.licenseNo);
          } catch (err) {
            failed.push({
              licenseNo: t.licenseNo,
              name: t.name,
              error: err && err.message ? err.message : String(err)
            });
          }
        });
      }

      if (sentLics.length === 0 && failed.length > 0) {
        throw new Error(failed.map(f => `${f.name || f.licenseNo}: ${f.error}`).join(' ／ '));
      }

      const todaySlash = UtilDate.toSlashYmd(new Date());
      const nowHm = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      const statusLabel = `${nowHm} 送信済`;
      RepoEntry.markInvitedDoctorsSent(sentLics, todaySlash, statusLabel, ctx.ss);

      RepoEntry.appendAccessLog(
        'ADMIN_WB',
        sentLics.join(','),
        '招待案内メール送信',
        '成功',
        `送信:${sentLics.length}名 / 失敗:${failed.length}名`,
        ctx.ss
      );

      return {
        ok: true,
        sentCount: sentLics.length,
        sentLicenseNos: sentLics,
        invitedDateSlash: todaySlash,
        statusLabel,
        failed,
        invitedDoctors: getEnrichedInvitedDoctors(ctx.ss)
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  /** 再送用に特定医師の招待送信ロックを解除する（招待日は履歴として残し、案内送信状態を「再送許可」にする） */
  function resetInviteSentLock(licenseNoInput) {
    const lic = UtilText.cleanText(licenseNoInput);
    if (!lic) throw new Error('医籍番号が指定されていません。');

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      RepoEntry.markInvitedDoctorsSent([lic], '', '再送許可', ss);
      RepoEntry.appendAccessLog('ADMIN_WB', lic, '招待ロック解除', '成功', '再送許可へ変更', ss);
      return {
        ok: true,
        licenseNo: lic,
        invitedDoctors: getEnrichedInvitedDoctors(ss)
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    getEnrichedInvitedDoctors,
    sendInviteMails,
    resetInviteSentLock
  });
})();