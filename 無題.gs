/**
 * 【1回完結ワンショットスクリプト】
 * 1. 「先行応募確認」を「2026上期」「2026下期」等へ期別アーカイブ振り分け
 * 2. 期別アーカイブのエリア別・バイネーム集計をログ出力
 * 3. 外部シフト表スプレッドシート（149sFLBCOof2rRjicvwEpD0a9vCGxgM-O-7rlDKyhTe4）の全シート集計＆「外部シフト集計_自動出力」シート書き出し
 */
function runOneShot_ArchiveAndExternalSummary() {
  // ★設定フラグ
  const REMOVE_ARCHIVED_FROM_CONFIRM = false; // 「先行応募確認」から移行済みの行を削除する場合は true に変更
  const TARGET_PERIODS = ['2026上期', '2026下期']; // 対象にする期（null にすると全期間すべて自動振り分け）
  const EXTERNAL_SHIFT_SS_ID = '149sFLBCOof2rRjicvwEpD0a9vCGxgM-O-7rlDKyhTe4';
  const WRITE_EXTERNAL_SUMMARY_SHEET = true; // 集計結果を現行SSの「外部シフト集計」シートにも表として書き出すか

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const SHIFT_TIME_RE = /(\d{1,2})(?:[:：](\d{2}))?\s*[～~〜\-－−ーｰ\u2010-\u2015\u2212]\s*(\d{1,2})(?:[:：](\d{2}))?/g;

  // --- 共通ヘルパー ---
  function toYmdSafe(val) {
    if (typeof UtilDate !== 'undefined' && typeof UtilDate.toYmd === 'function') {
      const d = UtilDate.toYmd(val);
      if (d) return d;
    }
    if (val instanceof Date && !isNaN(val.getTime())) {
      return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd');
    }
    const s = String(val || '').trim().normalize('NFKC');
    const m = s.match(/^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
    if (m) {
      return `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`;
    }
    return '';
  }

  function resolvePeriodName(ymd) {
    if (!ymd) return '';
    const y = Number(ymd.slice(0, 4));
    const m = Number(ymd.slice(5, 7));
    if (m >= 4 && m <= 9) return `${y}上期`;
    if (m >= 10) return `${y}下期`;
    return `${y - 1}下期`;
  }

  function calcNetWorkHours(sH, eH) {
    if (typeof UtilDate !== 'undefined' && typeof UtilDate.expandWorkHours === 'function') {
      const arr = UtilDate.expandWorkHours(sH, eH);
      if (arr && arr.length > 0) return arr.length;
    }
    let h = 0;
    for (let cur = sH; cur < eH; cur++) {
      if (cur >= 13 && cur < 15) continue; // 13-15休憩除外
      h++;
    }
    return Math.max(0, h);
  }

  function parseConfirmCell(raw) {
    const txt = String(raw || '').trim().normalize('NFKC');
    if (!txt || txt === '休' || txt === '-' || txt.includes('MQC')) return { hours: 0, slots: 0 };
    let hours = 0;
    let slots = 0;
    txt.split(/\r?\n/).forEach(line => {
      const l = line.trim();
      if (!l || l === '休' || l.includes('MQC')) return;
      SHIFT_TIME_RE.lastIndex = 0;
      let m;
      while ((m = SHIFT_TIME_RE.exec(l)) !== null) {
        const sH = Number(m[1]);
        const eH = Number(m[3]) + (Number(m[4] || 0) > 0 ? 1 : 0);
        if (eH > sH) {
          hours += calcNetWorkHours(sH, eH);
          slots += 1;
        }
      }
    });
    return { hours, slots };
  }

  function normalizeArea(rawArea, baseName, baseInfo) {
    const s = String(rawArea || '').trim();
    if (/大阪|関西|兵庫|京都|奈良/.test(s)) return '大阪';
    if (/神奈川/.test(s)) return '神奈川';
    if (/千葉/.test(s)) return '千葉';
    if (/埼玉/.test(s)) return '埼玉';
    if (/東京/.test(s)) return '東京';
    if (baseInfo && typeof baseInfo.resolveBaseKey === 'function' && baseName) {
      const bKey = baseInfo.resolveBaseKey(baseName, '小児科');
      const bObj = bKey && baseInfo.baseByKey ? baseInfo.baseByKey[bKey] : null;
      if (bObj && bObj.area) {
        if (/大阪|関西/.test(bObj.area)) return '大阪';
        if (/神奈川/.test(bObj.area)) return '神奈川';
        if (/千葉/.test(bObj.area)) return '千葉';
        if (/埼玉/.test(bObj.area)) return '埼玉';
      }
    }
    return '東京';
  }

  function parseYenNumber(val) {
    if (typeof val === 'number' && !isNaN(val)) return val;
    const cleaned = String(val || '').normalize('NFKC').replace(/[¥￥,円\s]/g, '');
    const n = Number(cleaned);
    return isNaN(n) ? 0 : n;
  }

  // =========================================================================
  // STEP 1: 「先行応募確認」から期別シート（2026上期・2026下期）へ一括アーカイブ
  // =========================================================================
  Logger.log('================ [STEP 1] 先行応募確認 → 期別アーカイブ作成 ================');
  const confirmSh = ss.getSheetByName('先行応募確認');
  const createdPeriods = [];

  if (!confirmSh || confirmSh.getLastRow() < 5) {
    Logger.log('「先行応募確認」シートが見つからないか、5行目以降のデータがありません。既存アーカイブシートを集計します。');
  } else {
    const lastRow = confirmSh.getLastRow();
    const lastCol = confirmSh.getLastColumn();
    const vals = confirmSh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const headers = vals.slice(0, 4);
    const buckets = {};
    const deleteRow1BasedList = [];

    for (let r = 4; r < vals.length; r++) {
      const ymd = toYmdSafe(vals[r][0]);
      if (!ymd) continue;
      const pName = resolvePeriodName(ymd);
      if (!pName) continue;
      if (TARGET_PERIODS && !TARGET_PERIODS.includes(pName)) continue;

      if (!buckets[pName]) buckets[pName] = [];
      buckets[pName].push(vals[r]);
      deleteRow1BasedList.push(r + 1);
    }

    Object.keys(buckets).sort().forEach(pName => {
      const rows = buckets[pName];
      let archSh = ss.getSheetByName(pName);
      if (!archSh) {
        archSh = ss.insertSheet(pName);
      } else {
        // 何回実行しても重複しないよう一旦クリアして最新状態で書き直す
        archSh.clearContents();
      }
      const outMatrix = headers.concat(rows);
      archSh.getRange(1, 1, outMatrix.length, lastCol).setValues(outMatrix);
      createdPeriods.push(pName);
      Logger.log('★シート [%s] に %s 日分の行をアーカイブ出力しました。', pName, rows.length);
    });

    if (REMOVE_ARCHIVED_FROM_CONFIRM && deleteRow1BasedList.length > 0) {
      for (let i = deleteRow1BasedList.length - 1; i >= 0; i--) {
        confirmSh.deleteRow(deleteRow1BasedList[i]);
      }
      Logger.log('★元シート「先行応募確認」から移行済みの %s 行を削除しました。', deleteRow1BasedList.length);
    }
  }

  // =========================================================================
  // STEP 2: 期別アーカイブ（2026上期 / 2026下期）のエリア別・バイネーム集計
  // =========================================================================
  Logger.log('================ [STEP 2] 期別アーカイブ集計（エリア別・バイネーム） ================');
  const baseInfo = (typeof RepoMaster !== 'undefined' && typeof RepoMaster.loadBases === 'function')
    ? RepoMaster.loadBases(ss)
    : null;

  const checkPeriods = TARGET_PERIODS || createdPeriods;
  checkPeriods.forEach(pName => {
    const sh = ss.getSheetByName(pName);
    if (!sh || sh.getLastRow() < 5) {
      Logger.log('--- [%s] データなし（シート未作成または空） ---', pName);
      return;
    }
    const vals = sh.getDataRange().getDisplayValues();
    const areaRow = vals[0] || [];
    const baseRow = vals[1] || [];
    const idRow = vals[2] || [];
    const nameRow = vals[3] || [];

    let totalHours = 0;
    let totalSlots = 0;
    const areaStats = {};
    const docStats = {};

    for (let r = 4; r < vals.length; r++) {
      const ymd = toYmdSafe(vals[r][0]);
      if (!ymd) continue;
      for (let c = 3; c < vals[r].length; c++) {
        const res = parseConfirmCell(vals[r][c]);
        if (res.hours <= 0 && res.slots <= 0) continue;

        const docName = String(nameRow[c] || '').trim() || `医籍:${String(idRow[c] || '').trim() || (c + 1)}列`;
        const area = normalizeArea(areaRow[c], baseRow[c], baseInfo);

        totalHours += res.hours;
        totalSlots += res.slots;

        if (!areaStats[area]) areaStats[area] = { hours: 0, slots: 0, docs: new Set() };
        areaStats[area].hours += res.hours;
        areaStats[area].slots += res.slots;
        areaStats[area].docs.add(docName);

        if (!docStats[docName]) docStats[docName] = { name: docName, area, hours: 0, slots: 0 };
        docStats[docName].hours += res.hours;
        docStats[docName].slots += res.slots;
      }
    }

    const areaLines = Object.keys(areaStats).map(a =>
      `  ・${a}: ${areaStats[a].hours}時間（${areaStats[a].slots}枠 / ${areaStats[a].docs.size}名）`
    );
    const docLines = Object.values(docStats)
      .sort((a, b) => b.hours - a.hours)
      .map(d => `  ・${d.name}（${d.area}）: ${d.hours}時間 / ${d.slots}枠（月平均 ${(d.hours / 6).toFixed(1)}h）`);

    Logger.log('■ [%s] 合計: %s 時間 ／ %s 枠 ／ 稼働医師 %s 名\n【エリア別】\n%s\n【医師別バイネーム】\n%s',
      pName, totalHours, totalSlots, Object.keys(docStats).length,
      areaLines.join('\n') || '  (なし)',
      docLines.join('\n') || '  (なし)'
    );
  });

  // =========================================================================
  // STEP 3: 外部シフト表スプレッドシート（149sFLBCOof2rRjicvwEpD0a9vCGxgM-O-7rlDKyhTe4）一括集計
  // =========================================================================
  Logger.log('================ [STEP 3] 外部シフト表スプレッドシート一括集計 ================');
  try {
    const extSs = SpreadsheetApp.openById(EXTERNAL_SHIFT_SS_ID);
    Logger.log('外部SSタイトル: [%s] / シート数: %s', extSs.getName(), extSs.getSheets().length);

    const extTitle = extSs.getName();
    const sheetSummaries = [];
    const clinicTotals = {};
    const monthTotals = {};
    let grandDays = 0;
    let grandHours = 0;
    let grandPay = 0;

    extSs.getSheets().forEach(sh => {
      const shName = sh.getName();
      const lr = sh.getLastRow();
      const lc = sh.getLastColumn();
      if (lr < 2 || lc < 3) return;

      const disp = sh.getRange(1, 1, lr, lc).getDisplayValues();
      // ヘッダー行探索（「日付」と「クリニック名」または「時間数」を含む行を探す）
      let headerIdx = -1;
      let colMap = {};
      for (let r = 0; r < Math.min(10, disp.length); r++) {
        const rowStr = disp[r].join('|');
        if (rowStr.includes('日付') && (rowStr.includes('クリニック') || rowStr.includes('時間') || rowStr.includes('曜日'))) {
          headerIdx = r;
          disp[r].forEach((h, idx) => {
            const key = String(h || '').trim();
            if (key === '日付') colMap.date = idx;
            else if (key.includes('クリニック') || key.includes('拠点') || key.includes('勤務先')) colMap.clinic = idx;
            else if (key.includes('開始')) colMap.start = idx;
            else if (key.includes('終了')) colMap.end = idx;
            else if (key === '時間数' || key === '稼働時間' || key === '時間') colMap.hours = idx;
            else if (key.includes('日給計') || key.includes('合計金額') || key === '日給') colMap.pay = idx;
            else if (key.includes('基本日給') && colMap.basePay === undefined) colMap.basePay = idx;
            else if (key.includes('加算額')) colMap.addPay = idx;
          });
          break;
        }
      }

      if (headerIdx === -1) {
        Logger.log('  スキップ（シフト表形式外）: シート [%s]', shName);
        return;
      }

      let shDays = 0;
      let shHours = 0;
      let shPay = 0;
      const workedDates = new Set();

      for (let r = headerIdx + 1; r < disp.length; r++) {
        const row = disp[r];
        const rawDate = row[colMap.date !== undefined ? colMap.date : 0];
        const ymd = toYmdSafe(rawDate);
        // 日付がない行（下部のサマリー欄など）はスキップして二重計上を防止
        if (!ymd) {
          // 「2026年11月」シート等で月なし「11/3」表記の場合のフォールバック
          const ymMatch = (shName + ' ' + extTitle).normalize('NFKC').match(/(\d{4})年\s*(\d{1,2})月/);
          const mdMatch = String(rawDate || '').normalize('NFKC').trim().match(/^(\d{1,2})[\/月](\d{1,2})/);
          if (!ymMatch || !mdMatch) continue;
        }

        const clinic = colMap.clinic !== undefined ? String(row[colMap.clinic] || '').trim() : '';
        const hrs = colMap.hours !== undefined ? parseYenNumber(row[colMap.hours]) : 0;
        let pay = colMap.pay !== undefined ? parseYenNumber(row[colMap.pay]) : 0;
        if (!pay && colMap.basePay !== undefined) {
          pay = parseYenNumber(row[colMap.basePay]) + (colMap.addPay !== undefined ? parseYenNumber(row[colMap.addPay]) : 0);
        }

        if (!clinic && hrs <= 0 && pay <= 0) continue;
        if (clinic === '休' || clinic === '-') continue;

        const dateKey = ymd || String(rawDate).trim();
        workedDates.add(dateKey);
        shHours += hrs;
        shPay += pay;

        const cKey = clinic || '（拠点未記載）';
        if (!clinicTotals[cKey]) clinicTotals[cKey] = { slots: 0, hours: 0, pay: 0 };
        clinicTotals[cKey].slots += 1;
        clinicTotals[cKey].hours += hrs;
        clinicTotals[cKey].pay += pay;

        const ymKey = ymd ? ymd.slice(0, 7) : shName;
        if (!monthTotals[ymKey]) monthTotals[ymKey] = { slots: 0, hours: 0, pay: 0 };
        monthTotals[ymKey].slots += 1;
        monthTotals[ymKey].hours += hrs;
        monthTotals[ymKey].pay += pay;
      }

      shDays = workedDates.size;
      grandDays += shDays;
      grandHours += shHours;
      grandPay += shPay;

      sheetSummaries.push({
        sheetName: shName,
        days: shDays,
        hours: shHours,
        pay: shPay
      });
    });

    Logger.log('■ 外部シフト表 全体合計: 出勤 %s 日 ／ 稼働 %s 時間 ／ 金額合計 %s 円',
      grandDays, grandHours, grandPay.toLocaleString('ja-JP'));

    Logger.log('【シート別内訳】\n%s',
      sheetSummaries.map(s => `  ・${s.sheetName}: ${s.days}日 / ${s.hours}時間 / ${s.pay.toLocaleString('ja-JP')}円`).join('\n') || '  (該当シートなし)'
    );

    Logger.log('【クリニック別内訳】\n%s',
      Object.keys(clinicTotals)
        .sort((a, b) => clinicTotals[b].hours - clinicTotals[a].hours)
        .map(k => `  ・${k}: ${clinicTotals[k].slots}枠 / ${clinicTotals[k].hours}時間 / ${clinicTotals[k].pay.toLocaleString('ja-JP')}円`)
        .join('\n') || '  (なし)'
    );

    if (WRITE_EXTERNAL_SUMMARY_SHEET && sheetSummaries.length > 0) {
      const outName = '外部シフト集計';
      let outSh = ss.getSheetByName(outName);
      if (!outSh) outSh = ss.insertSheet(outName);
      else outSh.clearContents();

      const outRows = [
        ['外部シフト表 集計レポート', extTitle, `実行日時: ${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')}`, ''],
        ['全体合計', `出勤 ${grandDays} 日`, `稼働 ${grandHours} 時間`, `${grandPay} 円`],
        ['', '', '', ''],
        ['【シート別集計】', '出勤日数', '稼働時間', '日給合計(円)']
      ];
      sheetSummaries.forEach(s => outRows.push([s.sheetName, s.days, s.hours, s.pay]));
      outRows.push(['', '', '', '']);
      outRows.push(['【クリニック別集計】', '枠数', '稼働時間', '日給合計(円)']);
      Object.keys(clinicTotals)
        .sort((a, b) => clinicTotals[b].hours - clinicTotals[a].hours)
        .forEach(k => outRows.push([k, clinicTotals[k].slots, clinicTotals[k].hours, clinicTotals[k].pay]));

      outSh.getRange(1, 1, outRows.length, 4).setValues(outRows);
      Logger.log('★集計表をシート [%s] にも書き出しました！', outName);
    }
  } catch (err) {
    Logger.log('外部シフト表SSの読み取りエラー: %s', err && err.stack ? err.stack : err.message);
  }
}