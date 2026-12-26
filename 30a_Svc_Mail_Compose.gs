/**
 * 役割: 担当者リスト取得および結果メール文面の組み立て（常勤＝ドクターサポート部・日給非表示 ／ 定非・スポット＝ドクターサポート事務局・担当者名＋日給表示）
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs
 */
const SvcMailCompose = (() => {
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

  function composeMailForDoctor(docInfo, targetEntries, period, cfg, provRefMap, staffNameRaw) {
    const fy = period && period.fiscalYear ? period.fiscalYear : new Date().getFullYear();
    const termPart = period && period.term ? `（${period.term}）` : '';
    const subject = `【送信専用】${fy}年度先行応募のご案内について`;
    const isFullTime = Boolean(docInfo.isFullTime);
    const cleanStaff = UtilText.cleanText(staffNameRaw);
    const operatorName = (cleanStaff && cleanStaff !== '事務局担当') ? cleanStaff : '';

    const adopted = targetEntries.filter(e => e.status === '確定')
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));
    const rejected = targetEntries.filter(e => e.status === '見送り')
      .sort((a, b) => (a.ymd < b.ymd ? -1 : (a.ymd > b.ymd ? 1 : a.startHour - b.startHour)));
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
          const wagePart = isFullTime ? '' : ` ／ ${formatEntryWageLine(first, provRefMap)}`;
          confirmedLines.push(`${startSlash}～${endSlash}\n【${baseLabel(first)}】 毎週${dow}曜日：${padHour(first.startHour)}～${padHour(first.endHour)}${wagePart}`);
        } else {
          grp.forEach(e => {
            const wagePart = isFullTime ? '' : ` ／ ${formatEntryWageLine(e, provRefMap)}`;
            confirmedLines.push(`${UtilDate.toSlashYmd(e.ymd)}（${e.dowJa}） 【${baseLabel(e)}】 ${padHour(e.startHour)}～${padHour(e.endHour)}${wagePart}`);
          });
        }
      });
    }

    const greetingLines = isFullTime
      ? (operatorName
          ? ['お疲れ様です。ドクターサポート部シフト管理チーム', `${operatorName}です。`]
          : ['お疲れ様です。ドクターサポート部シフト管理チームです。'])
      : [
          '平素より格別のご高配を賜り、厚く御礼申し上げます。',
          operatorName
            ? `キャップスクリニック ドクターサポート事務局の${operatorName}です。`
            : 'キャップスクリニック ドクターサポート事務局です。'
        ];

    const signatureOrgLine = isFullTime
      ? '医療法人社団ナイズ キャップスクリニック  ドクターサポート部'
      : '医療法人社団ナイズ キャップスクリニック  ドクターサポート事務局';

    const lines = [
      `${docInfo.name} 先生`,
      '',
      ...greetingLines,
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
      signatureOrgLine,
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
      licenseNo: docInfo.licenseNo,
      name: docInfo.name,
      to: docInfo.email,
      empType: docInfo.empType || 'スポット',
      isFullTime,
      adoptedCount: adopted.length,
      rejectedCount: rejected.length,
      entryIds: targetEntries.map(e => e.entryId),
      existingDraftId: targetEntries[0].draftId || '',
      subject,
      body: lines.join('\n')
    };
  }

  return Object.freeze({
    getActiveStaffList,
    composeMailForDoctor
  });
})();