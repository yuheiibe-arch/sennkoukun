/**
 * 役割: 結果メール文面の生成、caps365.jp中継APIへのHMAC署名付きリクエスト（下書き一括作成・確認後一括送信）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs
 */
const SvcMail = (() => {
  const PROP_RELAY_SECRET = 'CAPS_MAIL_RELAY_SECRET';

  /** ScriptPropertiesに設定されたCAPS連携用の共通秘密鍵を取得する */
  function getRelaySecret() {
    const sec = PropertiesService.getScriptProperties().getProperty(PROP_RELAY_SECRET);
    return UtilText.cleanText(sec);
  }

  /** スクリプトプロパティにCAPS連携用の共通秘密鍵を保存する（メニューまたは初期設定から利用） */
  function setRelaySecret(secretStr) {
    const clean = UtilText.cleanText(secretStr);
    if (!clean || clean.length < 16) throw new Error('秘密鍵は16文字以上のランダム文字列を設定してください。');
    PropertiesService.getScriptProperties().setProperty(PROP_RELAY_SECRET, clean);
  }

  /** 担当者シートから有効な担当者名リストを取得する */
  function getActiveStaffList(ssOpt) {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(Config.SHEETS.STAFF);
    if (!sh || sh.getLastRow() < 2) return ['事務局担当'];
    const list = [];
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([name, active]) => {
      const n = UtilText.cleanText(name);
      if (n && active !== false && String(active).toUpperCase() !== 'FALSE') list.push(n);
    });
    return list.length > 0 ? list : ['事務局担当'];
  }

  /** 時刻整数（例: 9, 18）を '09:00', '18:00' に整形する */
  function padHour(h) {
    return `${String(Number(h)).padStart(2, '0')}:00`;
  }

  /** 1枠分の日給表記（仮時給時は昨年度実績も明記、未登録時は別途ご案内）を作る（要件7.3） */
  function formatEntryWageLine(entry, provRefMap) {
    if (entry.dailyWage === null || isNaN(entry.dailyWage)) {
      return '日給：別途ご案内';
    }
    const fmt = Number(entry.dailyWage).toLocaleString('ja-JP');
    if (entry.isProvisional) {
      const ref = (provRefMap && provRefMap[entry.area]) || Config.RULES.PROVISIONAL_WAGE_REF[entry.area] || 20000;
      return `仮日給：${fmt}円（※昨年度実績：時給${Number(ref).toLocaleString('ja-JP')}円／確定後に正式案内）`;
    }
    return `日給：${fmt}円`;
  }

  /** 医師1名分の未送信（未送信 または 下書き作成済）の確定・見送り枠から件名・本文を生成する */
  function composeMailForDoctor(docInfo, targetEntries, period, cfg, provRefMap, staffName) {
    const K = Config.SETTING_KEYS;
    const subjTpl = UtilText.cleanText(cfg[K.MAIL_SUBJECT]) || Config.DEFAULT_MAIL.SUBJECT;
    const bodyTpl = String(cfg[K.MAIL_BODY] || Config.DEFAULT_MAIL.BODY);

    const adopted = targetEntries
      .filter(e => e.status === '確定')
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));
    const rejected = targetEntries
      .filter(e => e.status === '見送り')
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));

    const baseLabel = e => (Config.RULES.DUAL_DEPT_BASES.includes(e.base) ? `${e.base}${e.dept === '内科' ? '内科' : ''}` : e.base);

    let adoptedBlock = '';
    if (adopted.length > 0) {
      const lines = ['＜ご採用＞'];
      adopted.forEach(e => {
        lines.push(`${UtilDate.toSlashYmd(e.ymd)}（${e.dowJa}）【${baseLabel(e)}】${padHour(e.startHour)}-${padHour(e.endHour)}`);
        lines.push(formatEntryWageLine(e, provRefMap));
        lines.push('');
      });
      adoptedBlock = lines.join('\n') + '\n';
    }

    let rejectedBlock = '';
    if (rejected.length > 0) {
      const lines = ['＜お見送り＞'];
      rejected.forEach(e => {
        lines.push(`${UtilDate.toSlashYmd(e.ymd)}（${e.dowJa}）【${baseLabel(e)}】${padHour(e.startHour)}-${padHour(e.endHour)}`);
      });
      lines.push('');
      rejectedBlock = lines.join('\n') + '\n';
    }

    const replaceTokens = str => str
      .replace(/\{年度\}/g, String(period.fiscalYear))
      .replace(/\{期\}/g, period.term)
      .replace(/\{開始月\}/g, String(period.startMonth))
      .replace(/\{終了月\}/g, String(period.endMonth))
      .replace(/\{氏名\}/g, docInfo.name)
      .replace(/\{担当者名\}/g, staffName)
      .replace(/\{採用ブロック\}\r?\n?/g, adoptedBlock)
      .replace(/\{見送りブロック\}\r?\n?/g, rejectedBlock);

    return {
      licenseNo: docInfo.licenseNo,
      name: docInfo.name,
      to: docInfo.email,
      adoptedCount: adopted.length,
      rejectedCount: rejected.length,
      entryIds: targetEntries.map(e => e.entryId),
      existingDraftId: targetEntries[0].draftId || '',
      subject: replaceTokens(subjTpl),
      body: replaceTokens(bodyTpl).replace(/\n{3,}/g, '\n\n')
    };
  }

  /** 未送信（mailStatus !== '送信済'）の確定・見送り対象を医師ごとに集約してプレビュー一覧を返す */
  function getPendingMailTargets(staffNameOpt) {
    const ctx = SvcSlots.getCurrentContext();
    const staffList = getActiveStaffList(ctx.ss);
    const staffName = UtilText.cleanText(staffNameOpt) || staffList[0];
    const invitedMap = {};
    RepoEntry.getInvitedDoctors(ctx.ss).forEach(d => { invitedMap[d.licenseNo] = d; });

    const entries = RepoEntry.getAllEntries(ctx.ss).filter(e =>
      e.ymd >= ctx.period.startYmd &&
      e.ymd <= ctx.period.endYmd &&
      (e.status === '確定' || e.status === '見送り') &&
      e.mailStatus !== '送信済'
    );

    const byDoc = {};
    entries.forEach(e => {
      if (!byDoc[e.licenseNo]) byDoc[e.licenseNo] = [];
      byDoc[e.licenseNo].push(e);
    });

    const packages = Object.keys(byDoc).map(lic => {
      const list = byDoc[lic];
      const inv = invitedMap[lic];
      const docInfo = {
        licenseNo: lic,
        name: (inv && inv.name) || list[0].name,
        email: (inv && inv.email) || list[0].email
      };
      return composeMailForDoctor(docInfo, list, ctx.period, ctx.cfg, ctx.provRefMap, staffName);
    });

    return {
      period: ctx.period,
      staffList,
      selectedStaff: staffName,
      relayConfigured: Boolean(UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]) && getRelaySecret()),
      packages
    };
  }

  /** caps365.jp側の中継GAS APIへHMAC-SHA256署名付きPOSTリクエストを送る */
  function callCapsRelayApi(action, dataObj, relayUrl) {
    const secret = getRelaySecret();
    if (!relayUrl) throw new Error('設定シートの「URL_CAPSメール送信API」が未入力です。');
    if (!secret) throw new Error('CAPSメール連携の共通秘密鍵が未設定です。メニュー「メール連携の秘密鍵設定」を実行してください。');

    const timestamp = Date.now();
    const nonce = Utilities.getUuid();
    const bodyPayload = JSON.stringify({ action, timestamp, nonce, data: dataObj });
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
    try { parsed = JSON.parse(text); } catch (e) { /* HTML error fallback */ }
    if (code !== 200 || !parsed || !parsed.ok) {
      const errDetail = parsed && parsed.error ? parsed.error : `HTTP ${code}: ${text.slice(0, 180)}`;
      throw new Error(`caps365メールAPI通信エラー: ${errDetail}`);
    }
    return parsed;
  }

  /** Step 1: caps365.jp側のGmailに下書きを一括作成し、希望集約シートに「下書き作成済」とdraftIdを記録する */
  function createDraftsViaCaps(staffName) {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
      const targetData = getPendingMailTargets(staffName);
      if (targetData.packages.length === 0) {
        return { ok: true, count: 0, packages: [], message: '未送信の確定・見送りデータはありません。' };
      }

      const missingMail = targetData.packages.filter(p => !p.to);
      if (missingMail.length > 0) {
        throw new Error(`メールアドレスが空欄の医師がいます: ${missingMail.map(p => p.name).join(', ')}`);
      }

      const apiRes = callCapsRelayApi('CREATE_DRAFTS', {
        items: targetData.packages.map(p => ({
          licenseNo: p.licenseNo,
          to: p.to,
          subject: p.subject,
          body: p.body,
          replaceDraftId: p.existingDraftId
        }))
      }, relayUrl);

      const draftMap = {};
      (apiRes.results || []).forEach(r => { draftMap[r.licenseNo] = r.draftId; });

      const nowStr = UtilDate.nowTimestamp();
      const allEntries = RepoEntry.getAllEntries(ctx.ss);
      targetData.packages.forEach(pkg => {
        const dId = draftMap[pkg.licenseNo] || '';
        pkg.existingDraftId = dId;
        const idSet = new Set(pkg.entryIds);
        allEntries.forEach(e => {
          if (idSet.has(e.entryId)) {
            e.mailStatus = '下書き作成済';
            e.mailAt = nowStr;
            e.draftId = dId;
            e.staffName = targetData.selectedStaff;
          }
        });
      });

      RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      return { ok: true, count: targetData.packages.length, staffName: targetData.selectedStaff, packages: targetData.packages };
    } finally {
      lock.releaseLock();
    }
  }

  /** Step 2: 確認画面で承認された下書きを一括送信し、「送信済」を記録（マイページへ結果反映）する */
  function sendApprovedDraftsViaCaps(staffName) {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
      const allEntries = RepoEntry.getAllEntries(ctx.ss);

      const draftEntries = allEntries.filter(
        e => e.mailStatus === '下書き作成済' && e.draftId && (e.status === '確定' || e.status === '見送り')
      );
      if (draftEntries.length === 0) {
        throw new Error('送信対象の下書き（「下書き作成済」の行）がありません。先に下書きを作成してください。');
      }

      const uniqueDraftIds = [...new Set(draftEntries.map(e => e.draftId))];
      const apiRes = callCapsRelayApi('SEND_DRAFTS', { draftIds: uniqueDraftIds }, relayUrl);
      const sentSet = new Set((apiRes.sentDraftIds || []));

      const nowStr = UtilDate.nowTimestamp();
      let updatedRows = 0;
      allEntries.forEach(e => {
        if (e.mailStatus === '下書き作成済' && sentSet.has(e.draftId)) {
          e.mailStatus = '送信済';
          e.mailAt = nowStr;
          if (staffName) e.staffName = UtilText.cleanText(staffName);
          updatedRows++;
        }
      });

      RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      return {
        ok: true,
        sentMailCount: sentSet.size,
        updatedEntryCount: updatedRows,
        failed: apiRes.failed || []
      };
    } finally {
      lock.releaseLock();
    }
  }

  return Object.freeze({
    setRelaySecret,
    getPendingMailTargets,
    createDraftsViaCaps,
    sendApprovedDraftsViaCaps
  });
})();