/**
 * 役割: 結果メール文面の生成、および送信処理（中継APIまたはMailApp/GmailApp直接実行）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs
 */
const SvcMail = (() => {
  const PROP_RELAY_SECRET = 'CAPS_MAIL_RELAY_SECRET';
  const DEFAULT_CC = 'doctor-support@caps365.jp';

  function getRelaySecret() {
    return UtilText.cleanText(PropertiesService.getScriptProperties().getProperty(PROP_RELAY_SECRET));
  }

  function setRelaySecret(secretStr) {
    const clean = UtilText.cleanText(secretStr);
    if (!clean || clean.length < 16) throw new Error('秘密鍵は16文字以上のランダム文字列を設定してください。');
    PropertiesService.getScriptProperties().setProperty(PROP_RELAY_SECRET, clean);
  }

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

  function padHour(h) {
    return `${String(Number(h || 0)).padStart(2, '0')}:00`;
  }

  function formatEntryWageLine(entry, provRefMap) {
    if (entry.dailyWage === null || entry.dailyWage === undefined || entry.dailyWage === '' || isNaN(entry.dailyWage)) {
      return '日給：別途ご案内';
    }
    const fmt = Number(entry.dailyWage).toLocaleString('ja-JP');
    if (entry.isProvisional) {
      const ref = (provRefMap && provRefMap[entry.area]) || Config.RULES.PROVISIONAL_WAGE_REF[entry.area] || 20000;
      return `仮日給：${fmt}円（※昨年度実績：時給${Number(ref).toLocaleString('ja-JP')}円／確定後に正式案内）`;
    }
    return `日給：${fmt}円`;
  }

  function getDowShort(entry) {
    if (entry && entry.dowJa) return String(entry.dowJa).replace(/曜日$/, '');
    if (!entry || !entry.ymd) return '';
    const p = String(entry.ymd).split('-').map(Number);
    if (p.length !== 3) return '';
    return ['日', '月', '火', '水', '木', '金', '土'][new Date(p[0], p[1] - 1, p[2]).getDay()] || '';
  }

  function groupWeeklyEntries(entries, baseLabelFn) {
    const groups = [];
    const map = {};
    (entries || []).forEach(e => {
      const dow = getDowShort(e);
      const key = `${e.licenseNo}__${baseLabelFn(e)}__${dow}__${e.startHour}-${e.endHour}`;
      if (!map[key]) { map[key] = []; groups.push(map[key]); }
      map[key].push(e);
    });
    return groups;
  }

  function composeMailForDoctor(docInfo, targetEntries, period, cfg, provRefMap, staffName) {
    const fy = period && period.fiscalYear ? period.fiscalYear : new Date().getFullYear();
    const termPart = period && period.term ? `（${period.term}）` : '';
    const subject = `【送信専用】${fy}年度先行応募のご案内について`;

    const adopted = targetEntries.filter(e => e.status === '確定').sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));
    const rejected = targetEntries.filter(e => e.status === '見送り').sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));
    const baseLabel = e => (Config.RULES.DUAL_DEPT_BASES.includes(e.base) ? `${e.base}${e.dept === '内科' ? '内科' : ''}` : e.base);

    const confirmedLines = [];
    if (adopted.length > 0) {
      groupWeeklyEntries(adopted, baseLabel).forEach(grp => {
        const first = grp[0];
        const last = grp[grp.length - 1];
        const dow = getDowShort(first);
        if (grp.length >= 2 && dow) {
          const startSlash = UtilDate.toSlashYmd(period && period.startYmd ? period.startYmd : first.ymd);
          const endSlash = UtilDate.toSlashYmd(period && period.endYmd ? period.endYmd : last.ymd);
          confirmedLines.push(`${startSlash}～${endSlash}\n【${baseLabel(first)}】 毎週${dow}曜日：${padHour(first.startHour)}～${padHour(first.endHour)} ／ ${formatEntryWageLine(first, provRefMap)}`);
        } else {
          grp.forEach(e => {
            confirmedLines.push(`${UtilDate.toSlashYmd(e.ymd)}（${e.dowJa}） 【${baseLabel(e)}】 ${padHour(e.startHour)}～${padHour(e.endHour)} ／ ${formatEntryWageLine(e, provRefMap)}`);
          });
        }
      });
    }

    const lines = [
      `${docInfo.name} 先生`,
      '',
      '平素より格別のご高配を賜り、厚く御礼申し上げます。',
      'キャップスクリニック ドクターサポート事務局です。',
      '',
      `${fy}年度先行応募${termPart}につきまして、確認結果をご案内いたします。`,
      '',
      '■ ご勤務確定のシフト',
      confirmedLines.length > 0 ? confirmedLines.join('\n') : '・今回ご勤務確定となった枠はございません。'
    ];

    if (rejected.length > 0) {
      lines.push('', '■ 見送り枠');
      rejected.forEach(e => {
        lines.push(`${UtilDate.toSlashYmd(e.ymd)}（${e.dowJa}） 【${baseLabel(e)}】 ${padHour(e.startHour)}～${padHour(e.endHour)}`);
      });
    }

    lines.push(
      '',
      '※本メールでのご勤務確定のご案内とドクターサイト上のシフト反映は即時連動しておりません。',
      'ドクターサイトにて順次確定作業を行い、自動送信メールに添付の労働条件通知書発行をもって最終確定となります。',
      ' 最終確定後は、ドクターサイト「キャンセル申請」よりお願いいたします。',
      '',
      '※本メールは送信専用のため、ご質問等はドクターサイト「お問い合わせ」よりご連絡をお願いいたします。',
      '',
      '－－－－－－－－－－－－－－－－－－－－－－－－CAPS－■',
      '医療法人社団ナイズ キャップスクリニック  ドクターサポート事務局',
      'TEL：050-3187-6647',
      'Email：doctor-support@caps365.jp',
      '',
      '◇CAPS株式会社：https://caps365.jp/',
      '◇医療社団法人ナイズ：https://www.mnys.jp/?caps365-top-bnr',
      '住所：東京都港区六本木7-18-18住友不動産六本木通ビル 2F',
      'TEL：03-6804-5006 FAX：03-6404-5900',
      '■－CAPS－－－－－－－－－－－－－－－－－－－－－－－■'
    );

    return {
      licenseNo: docInfo.licenseNo, name: docInfo.name, to: docInfo.email,
      adoptedCount: adopted.length, rejectedCount: rejected.length,
      entryIds: targetEntries.map(e => e.entryId), existingDraftId: targetEntries[0].draftId || '',
      subject, body: lines.join('\n')
    };
  }

  function getPendingMailTargets(staffNameOpt) {
    const ctx = SvcSlots.getCurrentContext();
    const staffList = getActiveStaffList(ctx.ss);
    const staffName = UtilText.cleanText(staffNameOpt) || staffList[0];
    const invitedMap = {};
    RepoEntry.getInvitedDoctors(ctx.ss).forEach(d => { invitedMap[d.licenseNo] = d; });

    const entries = RepoEntry.getAllEntries(ctx.ss).filter(e =>
      e.ymd >= ctx.period.startYmd && e.ymd <= ctx.period.endYmd &&
      (e.status === '確定' || e.status === '見送り') && e.mailStatus !== '送信済'
    );
    const byDoc = {};
    entries.forEach(e => { if (!byDoc[e.licenseNo]) byDoc[e.licenseNo] = []; byDoc[e.licenseNo].push(e); });

    const packages = Object.keys(byDoc).map(lic => {
      const list = byDoc[lic];
      const inv = invitedMap[lic];
      return composeMailForDoctor({
        licenseNo: lic, name: (inv && inv.name) || list[0].name, email: (inv && inv.email) || list[0].email
      }, list, ctx.period, ctx.cfg, ctx.provRefMap, staffName);
    });

    const relayUrl = UtilText.cleanText(ctx.cfg[Config.SETTING_KEYS.URL_CAPS_MAIL_API]);
    return {
      period: ctx.period, staffList, selectedStaff: staffName,
      relayConfigured: Boolean(relayUrl && getRelaySecret()),
      packages
    };
  }

  function callCapsRelayApi(action, dataObj, relayUrl) {
    const secret = getRelaySecret();
    const bodyPayload = JSON.stringify({ action, timestamp: Date.now(), nonce: Utilities.getUuid(), data: dataObj });
    const sigBytes = Utilities.computeHmacSha256Signature(bodyPayload, secret, Utilities.Charset.UTF_8);
    const signature = sigBytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');

    const resp = UrlFetchApp.fetch(relayUrl, {
      method: 'post', contentType: 'application/json; charset=utf-8',
      payload: JSON.stringify({ payload: bodyPayload, signature }),
      followRedirects: true, muteHttpExceptions: true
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

  function hasRelayConfig(relayUrl) {
    return Boolean(relayUrl && getRelaySecret());
  }

  function buildItemsFromInputOrTargets(itemsOpt, staffName) {
    const targetData = getPendingMailTargets(staffName);
    const pkgByLic = {};
    targetData.packages.forEach(p => { pkgByLic[String(p.licenseNo)] = p; });

    if (Array.isArray(itemsOpt) && itemsOpt.length > 0) {
      return itemsOpt.map(it => {
        const basePkg = pkgByLic[String(it.licenseNo)] || {};
        return {
          licenseNo: it.licenseNo || basePkg.licenseNo || '', name: it.name || basePkg.name || '',
          to: it.to || basePkg.to || '', subject: it.subject || basePkg.subject || '',
          body: it.body || basePkg.body || '', replaceDraftId: it.replaceDraftId || basePkg.existingDraftId || '',
          entryIds: basePkg.entryIds || []
        };
      });
    }
    return targetData.packages.map(p => ({
      licenseNo: p.licenseNo, name: p.name, to: p.to, subject: p.subject, body: p.body,
      replaceDraftId: p.existingDraftId || '', entryIds: p.entryIds || []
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
        allEntries.forEach(e => {
          if ((idSet.has(e.entryId) || String(e.licenseNo) === String(pkg.licenseNo)) && (e.status === '確定' || e.status === '見送り')) {
            e.mailStatus = '下書き作成済'; e.mailAt = nowStr;
            if (dId) e.draftId = dId;
            if (staffName) e.staffName = staffName;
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
      const draftEntries = allEntries.filter(e =>
        e.mailStatus === '下書き作成済' && e.draftId && (e.status === '確定' || e.status === '見送り') &&
        (targetLicSet.size === 0 || targetLicSet.has(String(e.licenseNo)))
      );

      let sentLicSet = new Set();
      let sentDraftSet = new Set();
      let failedList = [];

      if (hasRelayConfig(relayUrl)) {
        if (draftEntries.length > 0) {
          const uniqueDraftIds = [...new Set(draftEntries.map(e => e.draftId))];
          const apiRes = callCapsRelayApi('SEND_DRAFTS', { draftIds: uniqueDraftIds }, relayUrl);
          sentDraftSet = new Set(apiRes.sentDraftIds || []);
          failedList = apiRes.failed || [];
        } else {
          const apiRes = callCapsRelayApi('SEND_DIRECT', {
            items: targetItems.map(p => ({ licenseNo: p.licenseNo, to: p.to, subject: p.subject, body: p.body }))
          }, relayUrl);
          sentLicSet = new Set((apiRes.sentLicenseNos || []).map(String));
          failedList = apiRes.failed || [];
          if (sentLicSet.size === 0 && failedList.length === 0) {
            targetItems.forEach(p => sentLicSet.add(String(p.licenseNo)));
          }
        }
      } else {
        targetItems.forEach(p => {
          try {
            MailApp.sendEmail({
              to: p.to,
              cc: DEFAULT_CC,
              subject: p.subject,
              body: p.body
            });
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
        const matchDirect = sentLicSet.size > 0 && targetLicSet.has(String(e.licenseNo)) && (e.status === '確定' || e.status === '見送り') && e.mailStatus !== '送信済';
        if (matchDraft || matchDirect) {
          e.mailStatus = '送信済'; e.mailAt = nowStr;
          if (staffName) e.staffName = staffName;
          updatedRows++;
        }
      });
      RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      return { ok: true, sentMailCount: Math.max(sentDraftSet.size, sentLicSet.size), updatedEntryCount: updatedRows, failed: failedList };
    } finally { lock.releaseLock(); }
  }

  return Object.freeze({ setRelaySecret, getPendingMailTargets, createDraftsViaCaps, sendApprovedDraftsViaCaps });
})();