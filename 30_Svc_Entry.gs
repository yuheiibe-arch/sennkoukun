/**
 * 役割: 医師マイページ情報の構築、応募送信（排他制御・二重採用防止・自身の重複防止）、審査中枠の取り下げ
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Entry.gs, 20_Domain_Overlap.gs, 30_Svc_Auth.gs, 30_Svc_Slots.gs
 */
const SvcEntry = (() => {
  /**
   * 医師画面向けに応募ステータスを表示用ラベルへ変換する（要件3 / 5.7）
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
      monthStatsMap[ym] = { ym, monthNum: Number(ym.split('-')[1]), confirmedHours: 0, pendingHours: 0, remainHours: ctx.monthlyLimit };
    });

    const activeCommitments = []; // 追加応募時の自身の時間重複ブロック用（審査中または確定）
    const formattedEntries = myEntries.map(e => {
      const visStatus = toDoctorVisibleStatus(e);
      const st = monthStatsMap[e.ym];
      if (st) {
        if (visStatus === '確定') st.confirmedHours += e.hours;
        else if (visStatus === '審査中') st.pendingHours += e.hours;
      }

      // 医師画面で「審査中」または「確定」として生きている枠（ただし事務局内部で見送り確定済・未送信の枠も念のため重複ブロック維持）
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
        visibleStatus: visStatus,
        canWithdraw: (visStatus === '審査中' && e.status === '未処理')
      };
    });

    Object.values(monthStatsMap).forEach(st => {
      st.remainHours = Math.max(0, ctx.monthlyLimit - st.confirmedHours);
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

  /**
   * 選択中リスト（カート）の一括応募送信（要件5.6 / 9）
   * ・LockServiceで排他制御し、送信直前に空き枠を再検証
   * ・他医師で確定済になった枠が含まれていればその枠だけ除外して残りを登録し通知する
   */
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

      // 最新の希望集約と最新の空き枠カードを取得して再検証
      const existingEntries = RepoEntry.getAllEntries(ctx.ss);
      const slotData = SvcSlots.getSlotsForDoctor(doctor.area, doctor.dept);
      const cardMap = {};
      slotData.cards.forEach(c => { cardMap[c.cardId] = c; });

      // 自身の既存応募枠（未処理・確定）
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

        // 自分自身の既存応募または今回カート内の他枠との時間重複チェック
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

      // 1. まず末尾に追記（行順序を変えない）
      RepoEntry.appendEntries(newEntries, ctx.ss);

      // 2. 被りフラグと当月確定累計のみ再評価して上書き（行順そのまま）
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

  /** マイページからの審査中枠の取り下げ（要件5.7: 確定・お見送り・下書き作成済以降は取り下げ不可） */
  function withdrawEntry(sessionToken, clientToken, entryIdInput) {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const targetId = UtilText.cleanText(entryIdInput);
    if (!targetId) throw new Error('取り下げ対象のIDが指定されていません。');

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const entries = RepoEntry.getAllEntries(ctx.ss);
      const target = entries.find(e => e.entryId === targetId && e.licenseNo === doctor.licenseNo);

      if (!target) throw new Error('該当する応募枠が見つかりません。');
      if (target.status === '取り下げ') throw new Error('すでに取り下げ済みです。');
      if (target.status !== '未処理' || target.mailStatus === '送信済') {
        throw new Error('事務局にて審査完了・確定手続きに入っているため、画面からの取り下げはできません。');
      }

      target.status = '取り下げ';
      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      const evaluated = DomainOverlap.evaluateEntries(entries, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      if (ctx.showOverlap) {
        SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      }

      RepoEntry.appendAccessLog(
        clientToken, doctor.licenseNo, '応募取り下げ', '成功',
        `${target.entryId} (${target.ymd} ${target.base} ${target.startHour}-${target.endHour})`, ctx.ss
      );

      return {
        ok: true,
        message: `${UtilDate.toSlashYmd(target.ymd)}【${target.base}】${target.startHour}:00-${target.endHour}:00 の応募を取り下げました。`,
        myPage: buildMyPageData(doctor, ctx.ss)
      };
    } finally {
      lock.releaseLock();
    }
  }

  return Object.freeze({
    buildMyPageData,
    submitCartEntries,
    withdrawEntry
  });
})();