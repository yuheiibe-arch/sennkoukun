/**
 * 役割: 応募送信・審査中枠取り下げのトランザクション制御（ロック外事前読込によるロック時間短縮・同時送信ジッター付き自動リトライ）
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 20_Domain_Overlap.gs, 25_Svc_EntryRules.gs, 30_Svc_Auth.gs, 30_Svc_Slots.gs
 */
const SvcEntry = (() => {
  function buildMyPageData(doctor, ssOpt, workdayProfileOpt) {
    return SvcEntryRules.buildMyPageData(doctor, ssOpt, workdayProfileOpt);
  }

  /** 複数医師の同時送信集中時にランダム待機（ジッター）を挟んで最大30秒間ロック取得を自動リトライする */
  function acquireEntryLockWithRetry(maxWaitMsOpt) {
    const maxWaitMs = Number(maxWaitMsOpt) || 30000;
    const lock = LockService.getScriptLock();
    const startMs = Date.now();

    while (Date.now() - startMs < maxWaitMs) {
      const remain = maxWaitMs - (Date.now() - startMs);
      const sliceMs = Math.min(4500, Math.max(1000, remain));
      if (lock.tryLock(sliceMs)) {
        return lock;
      }
      if (Date.now() - startMs >= maxWaitMs) break;
      Utilities.sleep(180 + Math.floor(Math.random() * 280));
    }

    throw new Error('現在アクセスが集中しております。選択した枠はそのまま保持されていますので、数秒待ってからもう一度送信ボタンを押してください。');
  }

  function syncEvaluatedEntriesAndCache(ctx, entriesToEvaluate) {
    const invited = RepoEntry.getInvitedDoctors(ctx.ss);
    const evaluated = DomainOverlap.evaluateEntries(entriesToEvaluate, invited, ctx.period, ctx.monthlyLimit);
    RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
    RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

    if (ctx.showOverlap) {
      SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
    }
  }

  function submitCartEntries(sessionToken, clientToken, cartItems, overtimeConsentedOpt, selectedExceptionMonthsOpt) {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    if (!Array.isArray(cartItems) || cartItems.length === 0) {
      throw new Error('選択中の応募枠がありません。');
    }

    // 外部ミラー読込を伴う医師プロファイル解決は排他ロックの外で事前に温めておく（ロック保持時間を約1秒前後に短縮）
    const preCtx = SvcSlots.getCurrentContext();
    if (!preCtx.period.isOpen) throw new Error('現在は先行応募の公開期間外です。');
    const preWarmedProfile = SvcEntryRules.resolveWorkdayProfileSafe(doctor.licenseNo, preCtx.period);

    const lock = acquireEntryLockWithRetry(30000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      if (!ctx.period.isOpen) throw new Error('現在は先行応募の公開期間外です。');

      const docArea = SvcSlots.normalizeDoctorArea(doctor.area);
      const areaState = docArea ? ctx.areaStates[docArea] : null;
      if (areaState) {
        if (areaState.isPreparing) {
          throw new Error(areaState.lockReason || `${docArea}エリアは現在準備中のため応募できません。`);
        }
        if (areaState.deadline && areaState.deadline.isExpired) {
          throw new Error(`${docArea}エリアの回答期限（${areaState.deadline.displayLabel}）を過ぎたため、応募の受付は終了いたしました。`);
        }
        if (areaState.stopAccept) {
          throw new Error(areaState.lockReason || `現在、${docArea}エリアの新規応募受付を停止しております。`);
        }
      } else if (ctx.stopAccept) {
        throw new Error('現在、新規応募の受付を停止しております。');
      }

      const existingEntries = RepoEntry.getAllEntries(ctx.ss);
      const slotData = SvcSlots.getSlotsForDoctor(doctor.area, doctor.dept);
      const profile = preWarmedProfile || SvcEntryRules.resolveWorkdayProfileSafe(doctor.licenseNo, slotData.period, slotData.holidayMap);
      const isFullTime = Boolean(profile && profile.isFullTime);
      const showWage = profile ? Boolean(profile.showWage) : !isFullTime;

      const myActive = existingEntries.filter(
        e => e.licenseNo === doctor.licenseNo && (e.status === '未処理' || e.status === '確定')
      );

      const overtimeConsented = Boolean(overtimeConsentedOpt);
      const selectedExceptionMonths = Array.isArray(selectedExceptionMonthsOpt) ? selectedExceptionMonthsOpt : [];

      const { acceptedItems, skippedItems, overLimitErrors, requiresConsent, exceptionMonths, releasedMonths } = SvcEntryRules.validateCartSubmission(
        cartItems,
        slotData.cards,
        myActive,
        profile,
        ctx.monthlyLimit,
        {
          overtimeConsented,
          selectedExceptionMonths,
          periodMonths: (slotData.period && slotData.period.months) || []
        }
      );

      if (overLimitErrors && overLimitErrors.length > 0) {
        return {
          ok: false,
          overLimit: true,
          requiresConsent: Boolean(requiresConsent),
          exceptionMonths: exceptionMonths || [],
          acceptedCount: 0,
          message: `お申し込み制限を超えている月があるため送信できません（${overLimitErrors.join(' ／ ')}）。確認画面で日程を調整いただくか、ご不明な点はドクターサイトよりお問い合わせください。`
        };
      }

      if (acceptedItems.length === 0) {
        RepoEntry.appendAccessLog(clientToken, doctor.licenseNo, '応募送信', '全件除外', skippedItems.join(' / '), ctx.ss);
        return {
          ok: false,
          acceptedCount: 0,
          skippedItems,
          message: '選択された枠はすでに確定済みまたは重複・連勤制限のため応募できませんでした。最新の空き枠をご確認ください。'
        };
      }

      const nowStr = UtilDate.nowTimestamp();
      const receiptId = 'R' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmmss') + '-' + doctor.licenseNo.slice(-3);
      const newEntries = acceptedItems.map(({ card, opt }, idx) => ({
        entryId: `${receiptId}-${idx + 1}`,
        receiptId,
        submittedAt: nowStr,
        licenseNo: doctor.licenseNo,
        name: doctor.name,
        email: doctor.email,
        area: doctor.area,
        base: card.canonical,
        dept: card.dept,
        baseKey: card.baseKey,
        ymd: card.ymd,
        ym: card.ym,
        dowJa: card.dowJa,
        startHour: opt.startHour,
        endHour: opt.endHour,
        hours: opt.hours,
        dailyWage: showWage ? opt.dailyWage : null,
        wageDetail: showWage ? (opt.wageDetail || '') : '常勤追加応募',
        isProvisional: showWage ? Boolean(opt.isProvisional) : false,
        status: '未処理',
        hasOverlap: false,
        monthlyConfirmedHours: 0,
        mailStatus: '未送信',
        mailAt: '',
        draftId: '',
        staffName: ''
      }));

      RepoEntry.appendEntries(newEntries, ctx.ss);
      syncEvaluatedEntriesAndCache(ctx, RepoEntry.getAllEntries(ctx.ss));

      const relNote = (releasedMonths && releasedMonths.length > 0) ? ` 86h未満例外指定月:${releasedMonths.join(',')}` : '';
      RepoEntry.appendAccessLog(
        clientToken, doctor.licenseNo, '応募送信', '成功',
        `受付ID:${receiptId} 登録:${newEntries.length}件 除外:${skippedItems.length}件${relNote}`, ctx.ss
      );

      return {
        ok: true,
        receiptId,
        acceptedCount: newEntries.length,
        skippedItems,
        exceptionMonths: releasedMonths || [],
        myPage: buildMyPageData(doctor, ctx.ss, profile)
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function withdrawEntries(sessionToken, clientToken, entryIdsInput, commentInput) {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const rawIds = Array.isArray(entryIdsInput) ? entryIdsInput : [entryIdsInput];
    const targetIds = Array.from(new Set(rawIds.map(id => UtilText.cleanText(id)).filter(Boolean)));
    const comment = UtilText.cleanText(commentInput || '').slice(0, 500);

    if (targetIds.length === 0) {
      throw new Error('取り下げ対象の枠が選択されていません。');
    }

    const preCtx = SvcSlots.getCurrentContext();
    const preProfile = SvcEntryRules.resolveWorkdayProfileSafe(doctor.licenseNo, preCtx.period);

    const lock = acquireEntryLockWithRetry(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const entries = RepoEntry.getAllEntries(ctx.ss);
      const targetSet = new Set(targetIds);
      const withdrawnItems = [];

      targetIds.forEach(id => {
        const hit = entries.find(e => e.entryId === id && e.licenseNo === doctor.licenseNo);
        if (!hit) {
          throw new Error(`該当する応募枠（ID: ${id}）が見つかりません。`);
        }
        if (hit.status === '取り下げ') {
          throw new Error(`${UtilDate.toSlashYmd(hit.ymd)}【${hit.base}】はすでに取り下げ済みです。`);
        }
        if (hit.status !== '未処理' || hit.mailStatus === '送信済') {
          throw new Error(`${UtilDate.toSlashYmd(hit.ymd)}【${hit.base}】は審査完了・確定手続きに入っているため取り下げできません。`);
        }
      });

      entries.forEach(e => {
        if (e.licenseNo === doctor.licenseNo && targetSet.has(e.entryId)) {
          e.status = '取り下げ';
          withdrawnItems.push(`${UtilDate.toSlashYmd(e.ymd)}【${e.base}】${e.startHour}:00-${e.endHour}:00`);
        }
      });

      syncEvaluatedEntriesAndCache(ctx, entries);

      const commentPart = comment ? ` / コメント:${comment}` : '';
      RepoEntry.appendAccessLog(
        clientToken, doctor.licenseNo, '応募取り下げ', '成功',
        `${withdrawnItems.join(', ')}${commentPart}`, ctx.ss
      );

      return {
        ok: true,
        withdrawnCount: withdrawnItems.length,
        withdrawnItems,
        comment,
        message: `${withdrawnItems.length} 件の審査中枠を取り下げました。`,
        myPage: buildMyPageData(doctor, ctx.ss, preProfile)
      };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function withdrawEntry(sessionToken, clientToken, entryIdInput, commentInput) {
    return withdrawEntries(sessionToken, clientToken, [entryIdInput], commentInput);
  }

  return Object.freeze({
    buildMyPageData,
    submitCartEntries,
    withdrawEntries,
    withdrawEntry
  });
})();