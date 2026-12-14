/**
 * 【調査・デバッグ用】定期非常勤の毎週パターン展開と、カレンダー上の日付ロック抜けを調査するスクリプト
 * 依存するファイル: 01_Util_Date.gs, SvcWorkdaySource.gs（存在する場合）
 */
function debug_checkWeeklySaturdayLock(licenseNoInput, targetYearInput) {
  const rawLic = String(licenseNoInput || '574039').trim();
  const yr = String(targetYearInput || '2026').replace(/[^0-9]/g, '') || '2026';

  const normLic = (typeof SvcWorkdayParser !== 'undefined' && typeof SvcWorkdayParser.toHalfWidth === 'function')
    ? SvcWorkdayParser.toHalfWidth(rawLic).replace(/[^0-9]/g, '').replace(/^0+/, '')
    : rawLic.replace(/[^0-9]/g, '').replace(/^0+/, '');

  Logger.log('調査開始 -> 入力医籍: %s / 正規化後: %s / 年度: %s', rawLic, normLic, yr);

  // 1. 医師情報スプレッドシート側の該当行と勤務備考を確認
  const docSsId = '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA';
  try {
    const docSs = SpreadsheetApp.openById(docSsId);
    docSs.getSheets().forEach(sh => {
      const name = String(sh.getName() || '').trim();
      if (name.indexOf(yr) === -1 && !/定期非常勤|常勤/.test(name)) return;
      const vals = sh.getDataRange().getDisplayValues();
      if (vals.length < 2) return;
      const headers = vals[0].map(h => String(h || '').trim());
      const licCol = headers.findIndex(h => h.indexOf('医籍') !== -1);
      const nameCol = headers.findIndex(h => /氏名|名前|医師/.test(h));
      const noteCol = headers.findIndex(h => /勤務備考|備考/.test(h));
      if (licCol < 0) return;

      for (let r = 1; r < vals.length; r++) {
        const cellLic = String(vals[r][licCol] || '').replace(/[^0-9]/g, '').replace(/^0+/, '');
        if (cellLic === normLic) {
          Logger.log('ヒットシート: %s (行 %s) | 氏名: %s | 勤務備考:\n%s',
            name, r + 1, nameCol >= 0 ? vals[r][nameCol] : '', noteCol >= 0 ? vals[r][noteCol] : '(列なし)');
        }
      }
    });
  } catch (e) {
    Logger.log('医師情報シート参照エラー: %s', e.message);
  }

  // 2. 現在のプロフィール展開結果（ownSlotsByDate）から土曜日の有無を確認
  if (typeof SvcWorkdaySource !== 'undefined' && typeof SvcWorkdaySource.loadDoctorProfile === 'function') {
    const prof = SvcWorkdaySource.loadDoctorProfile(normLic, yr, new Date());
    const slotsMap = (prof && prof.ownSlotsByDate) || {};
    const satStatus = [];
    const dates = UtilDate.enumerateDates(`${yr}-10-01`, `${Number(yr) + 1}-03-31`);

    dates.forEach(ymd => {
      const meta = UtilDate.getDayMeta(ymd);
      if (!meta || meta.dow !== 6) return;
      const hasSlot = Array.isArray(slotsMap[ymd]) && slotsMap[ymd].length > 0;
      satStatus.push(`${ymd}:${hasSlot ? 'LOCK(' + slotsMap[ymd].length + ')' : 'OPEN'}`);
    });

    Logger.log('isActiveFullTime: %s / isPartTime: %s', prof.isActiveFullTime, prof.isPartTime);
    Logger.log('2026-10〜2027-03 土曜日状況:\n%s', satStatus.join(', '));
    return prof;
  }

  return { ok: true };
}

/** エディタから引数なしで直接実行できるラッパー（医籍番号: 574039 / 年度: 2026） */
function debug_runSatLock_574039() {
  return debug_checkWeeklySaturdayLock('574039', 2026);
}