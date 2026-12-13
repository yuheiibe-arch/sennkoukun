/**
 * 役割: 医師マイページ情報の構築、応募送信（排他制御・二重採用防止・自身の重複防止）、審査中枠の取り下げ
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 20_Domain_Overlap.gs, 30_Svc_Auth.gs, 30_Svc_Slots.gs
 */
const SvcEntry = (() => {
  /**
   * 医師画面向けに応募ステータスを表示用ラベルへ変換する
   * ・確定・お見送りは結果メール送信済（mailStatus === '送信済'）の枠だけ開示し、それまでは「審査中」とする
   */
  function toDoctorVisibleStatus(entry) {
    if (entry.status === '取り下げ') return '取り下げ';
    if (entry.mailStatus === '送信済') {
      if (entry.status === '確定') return '確定';
      if (entry.status === '見送り') return 'お見送り';
    }
    return '審査中';
  }

  /** 医師本人のマイページデータ（月別時間サマリ＋応募履歴＋重複ブロック用の既存枠リスト）を構築する */
  function buildMyPageData(doctor, ssOpt) {
    const ctx = SvcSlots.getCurrentContext(ssOpt);
    const allEntries = RepoEntry.getAllEntries(ctx.ss);
    const myEntries = allEntries
      .filter(e => e.licenseNo === doctor.licenseNo && e.ymd >= ctx.period.startYmd && e.ymd <= ctx.period.endYmd)
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));

    const monthStatsMap = {};
    ctx.period.months.forEach(ym => {
      const [yStr, mStr] = ym.split('-');
      monthStatsMap[ym] = {
        ym,
        monthNum: Number(mStr),
        monthLabel: `${Number(yStr)}年${Number(mStr)}月`,
        confirmedHours: 0,
        pendingHours: 0,
        remainHours: ctx.monthlyLimit,
        remainingHours: ctx.monthlyLimit,
        limit: ctx.monthlyLimit,
        overLimit: false
      };
    });

    const activeCommitments = [];
    const formattedEntries = myEntries.map(e => {
      const visStatus = toDoctorVisibleStatus(e);
      const st = monthStatsMap[e.ym];
      if (st) {
        if (visStatus === '確定') st.confirmedHours += Number(e.hours || 0);
        else if (visStatus === '審査中') st.pendingHours += Number(e.hours || 0);
      }

      if (visStatus === '確定' || visStatus === '審査中') {
        activeCommitments.push({
          entryId: e.entryId,
          baseKey: e.baseKey,
          displayName: Config.RULES.DUAL_DEPT_BASES.includes(e.base) ? `${e.base}（${e.dept}）` : e.base,
          ymd: e.ymd,
          ym: e.ym,
          startHour: e.startHour,
          endHour: e.endHour,
          hours: e.hours,
          status: visStatus,
          visibleStatus: visStatus
        });
      }

      const displayName = Config.RULES.DUAL_DEPT_BASES.includes(e.base) ? `${e.base}（${e.dept}）` : e.base;
      return {
        entryId: e.entryId,
        receiptId: e.receiptId,
        submittedAt: e.submittedAt,
        base: e.base,
        displayName,
        dept: e.dept,
        ymd: e.ymd,
        ym: e.ym,
        dowJa: e.dowJa,
        startHour: e.startHour,
        endHour: e.endHour,
        hours: e.hours,
        dailyWage: e.dailyWage,
        wageDetail: e.wageDetail,
        isProvisional: e.isProvisional,
        status: visStatus,
        visibleStatus: visStatus,
        canWithdraw: (visStatus === '審査中' && e.status === '未処理')
      };
    });

    Object.values(monthStatsMap).forEach(st => {
      const rem = Math.max(0, ctx.monthlyLimit - st.confirmedHours);
      st.remainHours = rem;
      st.remainingHours = rem;
      st.limit = ctx.monthlyLimit;
      st.overLimit = st.confirmedHours > ctx.monthlyLimit;
    });

    return {
      period: ctx.period,
      monthlyLimit: ctx.monthlyLimit,
      stopAccept: ctx.stopAccept,
      months: ctx.period.months.map(ym => monthStatsMap[ym]),
      entries: formattedEntries,
      activeCommitments
    };
  }

  function submitCartEntries(sessionToken, clientToken, cartItems) {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    if (!Array.isArray(cartItems) || cartItems.length === 0) {
      throw new Error('選択中の応募枠がありません。');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      if (!ctx.period.isOpen) throw new Error('現在は先行応募の公開期間外です。');
      if (ctx.stopAccept) throw new Error('現在、新規応募の受付を停止しております。');

      const existingEntries = RepoEntry.getAllEntries(ctx.ss);
      const slotData = SvcSlots.getSlotsForDoctor(doctor.area, doctor.dept);
      const cardMap = {};
      slotData.cards.forEach(c => { cardMap[c.cardId] = c; });

      const myActive = existingEntries.filter(
        e => e.licenseNo === doctor.licenseNo && (e.status === '未処理' || e.status === '確定')
      );

      const acceptedItems = [];
      const skippedItems = [];
      const acceptedForOverlapCheck = [...myActive];

      cartItems.forEach(item => {
        const cardId = `${UtilText.cleanText(item.baseKey)}__${UtilDate.toYmd(item.ymd)}`;
        const card = cardMap[cardId];
        const reqOptId = UtilText.cleanText(item.optionId);
        const labelFallback = `${UtilText.cleanText(item.ymd)} ${UtilText.cleanText(item.baseName || item.baseKey)} (${item.startHour}-${item.endHour})`;

        if (!card) {
          skippedItems.push(`${labelFallback}：他の医師で確定済みとなったため除外されました`);
          return;
        }
        const matchedOpt = card.options.find(
          o => o.id === reqOptId || (o.startHour === Number(item.startHour) && o.endHour === Number(item.endHour))
        );
        if (!matchedOpt) {
          skippedItems.push(`${labelFallback}：一部時間帯が確定済みとなったため除外されました`);
          return;
        }

        const selfConflict = acceptedForOverlapCheck.find(
          a => a.ymd === card.ymd && UtilDate.hasHourOverlap(a.startHour, a.endHour, matchedOpt.startHour, matchedOpt.endHour)
        );
        if (selfConflict) {
          skippedItems.push(`${labelFallback}：ご自身の同日他枠（${selfConflict.base || selfConflict.baseKey} ${selfConflict.startHour}-${selfConflict.endHour}）と時間が重なるため除外されました`);
          return;
        }

        acceptedItems.push({ card, opt: matchedOpt });
        acceptedForOverlapCheck.push({
          base: card.canonical, baseKey: card.baseKey, ymd: card.ymd,
          startHour: matchedOpt.startHour, endHour: matchedOpt.endHour
        });
      });

      if (acceptedItems.length === 0) {
        RepoEntry.appendAccessLog(clientToken, doctor.licenseNo, '応募送信', '全件除外', skippedItems.join(' / '), ctx.ss);
        return {
          ok: false,
          acceptedCount: 0,
          skippedItems,
          message: '選択された枠はすでに確定済みまたは重複していたため応募できませんでした。最新の空き枠をご確認ください。'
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
        dailyWage: opt.dailyWage,
        wageDetail: opt.wageDetail,
        isProvisional: opt.isProvisional,
        status: '未処理',
        hasOverlap: false,
        monthlyConfirmedHours: 0,
        mailStatus: '未送信',
        mailAt: '',
        draftId: '',
        staffName: ''
      }));

      RepoEntry.appendEntries(newEntries, ctx.ss);

      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      const afterAll = RepoEntry.getAllEntries(ctx.ss);
      const evaluated = DomainOverlap.evaluateEntries(afterAll, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      if (ctx.showOverlap) {
        SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      }

      RepoEntry.appendAccessLog(
        clientToken, doctor.licenseNo, '応募送信', '成功',
        `受付ID:${receiptId} 登録:${newEntries.length}件 除外:${skippedItems.length}件`, ctx.ss
      );

      return {
        ok: true,
        receiptId,
        acceptedCount: newEntries.length,
        skippedItems,
        myPage: buildMyPageData(doctor, ctx.ss)
      };
    } finally {
      lock.releaseLock();
    }
  }

  /** マイページからの審査中枠の一括取り下げ（複数選択・コメント対応） */
  function withdrawEntries(sessionToken, clientToken, entryIdsInput, commentInput) {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const rawIds = Array.isArray(entryIdsInput) ? entryIdsInput : [entryIdsInput];
    const targetIds = Array.from(new Set(rawIds.map(id => UtilText.cleanText(id)).filter(Boolean)));
    const comment = UtilText.cleanText(commentInput || '').slice(0, 500);

    if (targetIds.length === 0) {
      throw new Error('取り下げ対象の枠が選択されていません。');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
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

      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      const evaluated = DomainOverlap.evaluateEntries(entries, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      if (ctx.showOverlap) {
        SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      }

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
        myPage: buildMyPageData(doctor, ctx.ss)
      };
    } finally {
      lock.releaseLock();
    }
  }

  /** 単件取り下げの互換ラッパー */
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