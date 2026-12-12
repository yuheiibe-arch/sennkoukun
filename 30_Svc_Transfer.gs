/**
 * 役割: 希望集約シートの並び替え・被り/80h再計算、および先行応募確認表（上部5行＝医師・6行目以降＝日付）への一括転記
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 10_Repo_Entry.gs, 20_Domain_Overlap.gs, 30_Svc_Slots.gs
 */
const SvcTransfer = (() => {
  const COLOR_CONFIRMED = '#CEEAD6'; // 確定: 緑
  const COLOR_OVERLAP   = '#FEEFC3'; // 被りあり(未処理): オレンジ
  const COLOR_WHITE     = '#FFFFFF'; // 未処理・見送り: 白

  /**
   * 希望集約シートの被りフラグ・当月確定累計・月間集計シートを更新する（sort=trueなら日付→拠点→時間順に整列）
   */
  function recalculateAndOptionallySort(doSort) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const invited = RepoEntry.getInvitedDoctors(ctx.ss);
      let entries = RepoEntry.getAllEntries(ctx.ss);
      if (doSort) {
        entries = DomainOverlap.sortEntriesForReview(entries);
      }
      const evaluated = DomainOverlap.evaluateEntries(entries, invited, ctx.period, ctx.monthlyLimit);
      RepoEntry.writeEntriesAll(evaluated.entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);
      // 確定変更によって空き枠が変わるためキャッシュも更新
      SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });

      return {
        entryCount: evaluated.entries.length,
        overLimitAlerts: evaluated.overLimitAlerts
      };
    } finally {
      lock.releaseLock();
    }
  }

  /**
   * 先行応募確認表（例: 2027上期）に「日付×医師マトリクス」を再生成して一括転記する（要件6.4）
   * ・1〜5行目: エリア / 勤務地 / 診療科 / 医籍番号 / 氏名
   * ・6行目以降: 対象期間の全日付（A列:日付、B列:曜日、C列以降:各招待医師の応募枠）
   */
  function transferToConfirmationMatrix() {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ctx = SvcSlots.getCurrentContext();
      const invitedAll = RepoEntry.getInvitedDoctors(ctx.ss);
      let entries = DomainOverlap.sortEntriesForReview(RepoEntry.getAllEntries(ctx.ss));
      const evaluated = DomainOverlap.evaluateEntries(entries, invitedAll, ctx.period, ctx.monthlyLimit);
      entries = evaluated.entries;

      RepoEntry.writeEntriesAll(entries, ctx.ss);
      RepoEntry.replaceMonthlySummary(evaluated.monthlySummaryRows, ctx.ss);

      // エリア(関東→関西) → 診療科(小児科→内科) → 登録順 で医師列を並べる
      const areaRank = { '関東': 1, '関西': 2 };
      const deptRank = { '小児科': 1, '内科': 2 };
      const doctors = [...invitedAll].sort((a, b) =>
        ((areaRank[a.area] || 9) - (areaRank[b.area] || 9)) ||
        ((deptRank[a.dept] || 9) - (deptRank[b.dept] || 9)) ||
        (a.rowNumber - b.rowNumber)
      );

      let sh = ctx.ss.getSheetByName(ctx.period.matrixSheetName);
      if (!sh) sh = ctx.ss.insertSheet(ctx.period.matrixSheetName);
      sh.clear();

      const dates = UtilDate.enumerateDates(ctx.period.startYmd, ctx.period.endYmd);
      if (doctors.length === 0) {
        RepoSheetInit.ensureMatrixTemplateSheet(ctx.ss, ctx.period);
        return { sheetName: ctx.period.matrixSheetName, doctorCount: 0, overLimitAlerts: evaluated.overLimitAlerts };
      }

      // 医師ごとの確定拠点集合と、(医籍番号×日付)ごとの対象枠（取り下げは転記しない）を集約
      const confirmedBasesByDoc = {};
      const cellEntriesMap = {};
      entries.forEach(e => {
        if (e.ymd < ctx.period.startYmd || e.ymd > ctx.period.endYmd) return;
        if (e.status === '取り下げ') return;

        if (e.status === '確定') {
          if (!confirmedBasesByDoc[e.licenseNo]) confirmedBasesByDoc[e.licenseNo] = new Set();
          confirmedBasesByDoc[e.licenseNo].add(e.base);
        }
        const ck = `${e.licenseNo}__${e.ymd}`;
        if (!cellEntriesMap[ck]) cellEntriesMap[ck] = [];
        cellEntriesMap[ck].push(e);
      });

      // 見出し5行の組み立て（勤務地は確定拠点が1つだけならその正規拠点名、0または2つ以上なら空白）
      const rowArea = ['', 'エリア'];
      const rowBase = ['', '勤務地'];
      const rowDept = ['', '診療科'];
      const rowLic  = ['', '医籍番号'];
      const rowName = ['日付', '曜日／氏名'];

      doctors.forEach(d => {
        const cSet = confirmedBasesByDoc[d.licenseNo];
        const singleBase = (cSet && cSet.size === 1) ? Array.from(cSet)[0] : '';
        rowArea.push(d.area);
        rowBase.push(singleBase);
        rowDept.push(d.dept);
        rowLic.push(d.licenseNo);
        rowName.push(d.name);
      });

      const totalCols = 2 + doctors.length;
      const values = [rowArea, rowBase, rowDept, rowLic, rowName];
      const bgs = Array.from({ length: 5 }, () => Array(totalCols).fill('#E8F0FE'));
      const lines = Array.from({ length: 5 }, () => Array(totalCols).fill('none'));

      // 6行目以降の日付×医師セル生成
      dates.forEach(ymd => {
        const dm = UtilDate.getDayMeta(ymd);
        const valRow = [UtilDate.toSlashYmd(ymd), `(${dm.dowJa})`];
        const bgRow  = [COLOR_WHITE, dm.dow === 0 ? '#FCE8E6' : (dm.dow === 6 ? '#E8F0FE' : COLOR_WHITE)];
        const lnRow  = ['none', 'none'];

        doctors.forEach(d => {
          const list = cellEntriesMap[`${d.licenseNo}__${ymd}`] || [];
          if (list.length === 0) {
            valRow.push('');
            bgRow.push(COLOR_WHITE);
            lnRow.push('none');
            return;
          }

          const cellText = list.map(e => `${e.base}${e.startHour}-${e.endHour}`).join('／');
          valRow.push(cellText);

          const hasConfirmed = list.some(e => e.status === '確定');
          const hasPendingOverlap = list.some(e => e.status === '未処理' && e.hasOverlap);
          const allRejected = list.every(e => e.status === '見送り');

          bgRow.push(hasConfirmed ? COLOR_CONFIRMED : (hasPendingOverlap ? COLOR_OVERLAP : COLOR_WHITE));
          lnRow.push(allRejected ? 'line-through' : 'none');
        });

        values.push(valRow);
        bgs.push(bgRow);
        lines.push(lnRow);
      });

      const fullRange = sh.getRange(1, 1, values.length, totalCols);
      fullRange.setValues(values);
      fullRange.setBackgrounds(bgs);
      fullRange.setFontLines(lines);
      sh.getRange(1, 1, 5, totalCols).setFontWeight('bold');
      sh.setFrozenRows(5);
      sh.setFrozenColumns(2);
      sh.setColumnWidth(1, 100);
      sh.setColumnWidth(2, 85);

      // 同一セル内に「確定」と「見送り」が混在する場合の部分取り消し線をRichTextで正確に適用
      dates.forEach((ymd, dIdx) => {
        doctors.forEach((d, docIdx) => {
          const list = cellEntriesMap[`${d.licenseNo}__${ymd}`] || [];
          if (list.length <= 1) return;
          const hasRej = list.some(e => e.status === '見送り');
          const hasOther = list.some(e => e.status !== '見送り');
          if (!hasRej || !hasOther) return;

          const builder = SpreadsheetApp.newRichTextValue();
          const segments = list.map(e => ({ text: `${e.base}${e.startHour}-${e.endHour}`, rej: e.status === '見送り' }));
          const fullStr = segments.map(s => s.text).join('／');
          builder.setText(fullStr);
          const strikeStyle = SpreadsheetApp.newTextStyle().setStrikethrough(true).build();
          let pos = 0;
          segments.forEach(seg => {
            if (seg.rej) builder.setTextStyle(pos, pos + seg.text.length, strikeStyle);
            pos += seg.text.length + 1;
          });
          sh.getRange(6 + dIdx, 3 + docIdx).setRichTextValue(builder.build());
        });
      });

      SvcSlots.rebuildSlotsCache({ refreshHolidays: false, refreshCoords: false });
      return {
        sheetName: ctx.period.matrixSheetName,
        doctorCount: doctors.length,
        overLimitAlerts: evaluated.overLimitAlerts
      };
    } finally {
      lock.releaseLock();
    }
  }

  return Object.freeze({
    recalculateAndOptionallySort,
    transferToConfirmationMatrix
  });
})();