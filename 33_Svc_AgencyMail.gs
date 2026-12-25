/**
 * 役割: 紹介会社転送メール（エムスリー／民間医局［関東・関西］）の送信・dr.saiyo@mnys.jp発信/CC制御・送信済ロック＆解除サービス
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs
 */
const SvcAgencyMail = (() => {
  const M3_TO_EMAIL = (Config.RULES && Config.RULES.M3_SPOT_EMAIL) || 'career_spot@m3career.com';
  const MINKAN_KANTO_EMAIL = (Config.RULES && Config.RULES.MINKAN_KANTO_EMAIL) || 'cc-hkt@medical-principle.co.jp';
  const MINKAN_KANSAI_EMAIL = (Config.RULES && Config.RULES.MINKAN_KANSAI_EMAIL) || 'cc-onw@medical-principle.co.jp';
  const AGENCY_FROM_EMAIL = (Config.RULES && Config.RULES.AGENCY_FROM_EMAIL) || 'dr.saiyo@mnys.jp';
  const AGENCY_CC_EMAIL = (Config.RULES && Config.RULES.AGENCY_CC_EMAIL) || 'dr.saiyo@mnys.jp';
  const SENDER_DISPLAY_NAME = '医療法人社団ナイズ ドクターサポート事務局';

  function resolveEntryRegion(entry, fallbackDocArea) {
    const raw = UtilText.cleanText((entry && entry.area) || fallbackDocArea);
    const base = UtilText.cleanText(entry && entry.base);
    if (raw === '関西' || /^(大阪|兵庫|京都|奈良|滋賀|和歌山)/.test(raw)) return '関西';
    if (/東岸和田|阿波座|天美|堺鉄砲町|長吉長原|鶴見緑地|豊中|今里|千里丘|あべの/.test(base)) return '関西';
    return '関東';
  }

  function resolveAgencyToEmail(agency, targetArea) {
    if (agency === 'エムスリー') return M3_TO_EMAIL;
    if (agency === '民間医局') {
      return targetArea === '関西' ? MINKAN_KANSAI_EMAIL : MINKAN_KANTO_EMAIL;
    }
    return '';
  }

  /**
   * 実行アカウントが dr.saiyo@mnys.jp 本人または送信エイリアスを持っている場合は from: dr.saiyo@mnys.jp で送信し、
   * エイリアス権限がない担当者アカウントの場合はエラーで止めず replyTo: dr.saiyo@mnys.jp + cc: dr.saiyo@mnys.jp で確実に送信する
   */
  function sendSingleAgencyEmail(toAddr, ccAddr, subject, body) {
    let activeEmail = '';
    try {
      activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    } catch (e) {}

    const targetFrom = AGENCY_FROM_EMAIL.toLowerCase();
    let usedFromAlias = false;

    try {
      if (typeof GmailApp !== 'undefined') {
        if (activeEmail === targetFrom) {
          GmailApp.sendEmail(toAddr, subject, body, {
            cc: ccAddr,
            name: SENDER_DISPLAY_NAME
          });
          return { usedFrom: AGENCY_FROM_EMAIL, mode: 'direct_owner' };
        }

        const aliases = (GmailApp.getAliases() || []).map(a => String(a || '').trim().toLowerCase());
        if (aliases.indexOf(targetFrom) !== -1) {
          GmailApp.sendEmail(toAddr, subject, body, {
            from: AGENCY_FROM_EMAIL,
            cc: ccAddr,
            replyTo: AGENCY_FROM_EMAIL,
            name: SENDER_DISPLAY_NAME
          });
          usedFromAlias = true;
          return { usedFrom: AGENCY_FROM_EMAIL, mode: 'gmail_alias' };
        }

        GmailApp.sendEmail(toAddr, subject, body, {
          cc: ccAddr,
          replyTo: AGENCY_FROM_EMAIL,
          name: SENDER_DISPLAY_NAME
        });
        return { usedFrom: activeEmail || '実行ユーザー', mode: 'gmail_reply_to' };
      }
    } catch (gmailErr) {
      if (usedFromAlias) throw gmailErr;
    }

    MailApp.sendEmail({
      to: toAddr,
      cc: ccAddr,
      replyTo: AGENCY_FROM_EMAIL,
      name: SENDER_DISPLAY_NAME,
      subject,
      body
    });
    return { usedFrom: activeEmail || '実行ユーザー', mode: 'mailapp_reply_to' };
  }

  /**
   * 紹介会社（エムスリー／民間医局）宛にレビュー済みの通知メールを一括送信し、該当応募行を「送信済」にロックする
   * itemsInput: [{ itemKey, licenseNo, name, agency, targetArea, subject, body, staffName }]
   */
  function sendAgencyMails(itemsInput) {
    const rawItems = Array.isArray(itemsInput) ? itemsInput : [];
    if (rawItems.length === 0) {
      throw new Error('紹介会社へ送信する対象が選択されていません。');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const invitedMap = {};
      RepoEntry.getInvitedDoctors(ctx.ss).forEach(d => { invitedMap[String(d.licenseNo)] = d; });
      const allEntries = RepoEntry.getAllEntries(ctx.ss);

      const validPayloads = [];
      rawItems.forEach(it => {
        const lic = UtilText.cleanText(it && it.licenseNo);
        if (!lic) return;
        const inv = invitedMap[lic];
        if (!inv || !inv.hasAgency) {
          throw new Error(`${(inv && inv.name) || lic} 先生は所属元が「エムスリー」または「民間医局」ではないため対象外です。`);
        }

        const agency = inv.agency;
        const targetArea = UtilText.cleanText(it.targetArea) || '';
        const toAddr = resolveAgencyToEmail(agency, targetArea || inv.area);
        if (!toAddr) {
          throw new Error(`${inv.name} 先生の紹介会社宛先アドレスを解決できませんでした。`);
        }

        const docEntries = allEntries.filter(e => {
          if (String(e.licenseNo) !== lic || e.status === '取り下げ') return false;
          if (e.ymd < ctx.period.startYmd || e.ymd > ctx.period.endYmd) return false;
          if (agency === '民間医局' && targetArea) {
            return resolveEntryRegion(e, inv.area) === targetArea;
          }
          return true;
        });

        const pendingCnt = docEntries.filter(e => e.status === '未処理').length;
        const confirmedCnt = docEntries.filter(e => e.status === '確定').length;
        if (pendingCnt > 0) {
          throw new Error(`${inv.name} 先生に未処理の応募枠（${pendingCnt}件）が残っているため送信できません。先に採否を確定してください。`);
        }
        if (confirmedCnt === 0) {
          throw new Error(`${inv.name} 先生は該当エリアの採用（確定）枠が0件のため送信対象外です。`);
        }

        const subj = UtilText.cleanText(it.subject);
        const body = String(it.body || '').trim();
        if (!subj || !body) {
          throw new Error(`${inv.name} 先生の件名または本文が空です。`);
        }

        validPayloads.push({
          itemKey: UtilText.cleanText(it.itemKey) || `${lic}__${targetArea || 'ALL'}`,
          licenseNo: lic,
          name: inv.name || UtilText.cleanText(it.name) || lic,
          agency,
          targetArea,
          docDefaultArea: inv.area || '',
          to: toAddr,
          cc: AGENCY_CC_EMAIL,
          subject: subj,
          body,
          staffName: UtilText.cleanText(it.staffName)
        });
      });

      const sentItems = [];
      const failed = [];
      const sendModes = new Set();

      validPayloads.forEach(p => {
        try {
          const sendInfo = sendSingleAgencyEmail(p.to, p.cc, p.subject, p.body);
          sendModes.add(sendInfo.mode);
          sentItems.push(p);
        } catch (err) {
          failed.push({
            itemKey: p.itemKey,
            licenseNo: p.licenseNo,
            name: p.name,
            agency: p.agency,
            error: err && err.message ? err.message : String(err)
          });
        }
      });

      if (sentItems.length === 0 && failed.length > 0) {
        throw new Error(failed.map(f => `${f.name}（${f.agency}）: ${f.error}`).join(' ／ '));
      }

      const nowStr = UtilDate.nowTimestamp();
      let updatedRows = 0;
      allEntries.forEach(e => {
        if (e.status === '取り下げ') return;
        if (e.ymd < ctx.period.startYmd || e.ymd > ctx.period.endYmd) return;

        const hit = sentItems.find(p => {
          if (String(e.licenseNo) !== p.licenseNo) return false;
          if (p.agency === '民間医局' && p.targetArea) {
            return resolveEntryRegion(e, p.docDefaultArea) === p.targetArea;
          }
          return true;
        });
        if (hit) {
          e.agencyMailStatus = '送信済';
          e.agencyMailAt = nowStr;
          updatedRows++;
        }
      });
      RepoEntry.writeEntriesAll(allEntries, ctx.ss);

      const summaryLog = sentItems.map(p => `${p.name}[${p.agency}->${p.to}]`).join(', ');
      RepoEntry.appendAccessLog(
        'ADMIN_WB',
        sentItems.map(p => p.licenseNo).join(','),
        '紹介会社転送メール送信',
        '成功',
        `CC:${AGENCY_CC_EMAIL} / mode:${Array.from(sendModes).join('+')} / ${summaryLog}`,
        ctx.ss
      );

      return {
        ok: true,
        sentCount: sentItems.length,
        sentItemKeys: sentItems.map(p => p.itemKey),
        sentLicenseNos: Array.from(new Set(sentItems.map(p => p.licenseNo))),
        updatedEntryCount: updatedRows,
        usedAliasDirectly: sendModes.has('gmail_alias') || sendModes.has('direct_owner'),
        sentAt: nowStr,
        failed
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  /** 再送用に特定医師（または `医籍番号__関東/関西` キー）の「紹介会社メール状態」ロックを解除する */
  function resetAgencyMailLock(keyOrLicInput) {
    const rawKey = UtilText.cleanText(keyOrLicInput);
    if (!rawKey) throw new Error('ロック解除対象が指定されていません。');
    const [licPart, areaPart] = rawKey.split('__');
    const lic = UtilText.cleanText(licPart);

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const inv = RepoEntry.getInvitedDoctors(ctx.ss).find(d => String(d.licenseNo) === lic);
      const allEntries = RepoEntry.getAllEntries(ctx.ss);
      let changed = 0;

      allEntries.forEach(e => {
        if (String(e.licenseNo) !== lic || e.agencyMailStatus !== '送信済') return;
        if (areaPart && (areaPart === '関東' || areaPart === '関西')) {
          if (resolveEntryRegion(e, inv && inv.area) !== areaPart) return;
        }
        e.agencyMailStatus = '未送信';
        changed++;
      });

      if (changed > 0) {
        RepoEntry.writeEntriesAll(allEntries, ctx.ss);
      }
      RepoEntry.appendAccessLog('ADMIN_WB', lic, '紹介会社メールロック解除', '成功', `key:${rawKey} / 対象行:${changed}件`, ctx.ss);
      return { ok: true, itemKey: rawKey, licenseNo: lic, targetArea: areaPart || '', changedCount: changed };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  return Object.freeze({
    M3_TO_EMAIL,
    MINKAN_KANTO_EMAIL,
    MINKAN_KANSAI_EMAIL,
    AGENCY_FROM_EMAIL,
    AGENCY_CC_EMAIL,
    sendAgencyMails,
    sendM3AgencyMails: sendAgencyMails,
    resetAgencyMailLock,
    resetM3AgencyMailLock: resetAgencyMailLock
  });
})();