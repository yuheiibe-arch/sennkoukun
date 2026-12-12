/**
 * 役割: 外部スプレッドシートの対象シート（年度・期に応じた動的解決）と見出し行・列位置の自動特定
 * 依存するファイル: 00_Config.gs, 01_Util_Text.gs
 */
const SheetResolver = (() => {
  /** 見出しセル文字列を検索用に正規化する（改行や空白を除去） */
  function normHeader(cell) {
    return String(cell || '').normalize('NFKC').replace(/[\r\n\s]+/g, '').trim();
  }

  /**
   * シート先頭10行以内から見出し行と各論理カラムの0始まりインデックスを動的に特定する
   */
  function locateHeaderAndColumns(sheet, schemaDef) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow === 0 || lastCol === 0) return null;

    const scanRowCount = Math.min(10, lastRow);
    const topRows = sheet.getRange(1, 1, scanRowCount, lastCol).getDisplayValues();
    const colSpecs = schemaDef.columns || {};
    const colKeys = Object.keys(colSpecs);

    let best = null;

    for (let r = 0; r < topRows.length; r++) {
      const rowNorm = topRows[r].map(normHeader);
      const colMap = {};
      let matchedCount = 0;
      let missingRequired = [];

      colKeys.forEach(key => {
        const spec = colSpecs[key];
        const excludes = (spec.exclude || []).map(normHeader);
        let foundIdx = -1;

        // 1. 完全一致を優先して探す
        for (const kw of spec.match) {
          const target = normHeader(kw);
          foundIdx = rowNorm.findIndex(h => h && h === target && !excludes.some(ex => h.includes(ex)));
          if (foundIdx >= 0) break;
        }
        // 2. 見つからなければ部分一致で探す
        if (foundIdx < 0) {
          for (const kw of spec.match) {
            const target = normHeader(kw);
            foundIdx = rowNorm.findIndex(h => h && h.includes(target) && !excludes.some(ex => h.includes(ex)));
            if (foundIdx >= 0) break;
          }
        }

        if (foundIdx >= 0) {
          colMap[key] = foundIdx;
          matchedCount++;
        } else if (spec.required) {
          missingRequired.push(spec.match[0]);
        }
      });

      // 接頭辞一致の複数列（例：「表記揺れ2」「表記揺れ3」…）を配列で収集
      const multiColMap = {};
      if (schemaDef.prefixColumns) {
        Object.keys(schemaDef.prefixColumns).forEach(pKey => {
          const prefix = normHeader(schemaDef.prefixColumns[pKey]);
          multiColMap[pKey] = [];
          rowNorm.forEach((h, idx) => {
            if (h && h.startsWith(prefix)) multiColMap[pKey].push(idx);
          });
        });
      }

      if (missingRequired.length === 0 && matchedCount > 0) {
        if (!best || matchedCount > best.matchedCount) {
          best = {
            headerRowIndex: r, // 0-based
            colMap,
            multiColMap,
            matchedCount,
            rawHeaders: topRows[r]
          };
        }
      }
    }
    return best;
  }

  /**
   * 年度・期依存シート（医師情報の常勤/定期非常勤、時給マスタ）をgidに依存せずシート名から動的解決する
   */
  function findDynamicPeriodSheet(ss, kind, fiscalYear, term) {
    const sheets = ss.getSheets();
    const fy = String(fiscalYear);
    const tm = String(term);

    if (kind === 'DOCTOR_FULLTIME') {
      // 「常勤2027年度」「常勤2027」等にマッチ（「非常勤」を含まない）
      return sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes('常勤') && !n.includes('非常勤') && n.includes(fy);
      }) || null;
    }

    if (kind === 'DOCTOR_PARTTIME') {
      // 「定期非常勤2027年度」「定期非常勤2027」等にマッチ
      return sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes('定期非常勤') && n.includes(fy);
      }) || null;
    }

    if (kind === 'WAGE_MASTER') {
      // 第1優先: 「2027上期時給」「2027年度上期時給」
      let hit = sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes(tm) && n.includes('時給');
      });
      if (hit) return hit;

      // 第2優先: 「2027上期」（時給の文字が省略された場合）
      hit = sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes(tm);
      });
      if (hit) return hit;

      // 第3優先: 通年時給シート「2027時給」「2027年度時給」
      return sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes('時給');
      }) || null;
    }

    return null;
  }

  /**
   * 固定概念マスタ（拠点マスタ・医師マスタ・休館日・アクセス）をシート名 → gid → 全シート見出し走査の順で特定する
   */
  function resolveGeneralMaster(urlOrId, schemaDef) {
    const { spreadsheetId, gid } = UtilText.parseSpreadsheetUrl(urlOrId);
    if (!spreadsheetId) {
      return { ok: false, reason: 'URLが未設定または不正です' };
    }
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheets = ss.getSheets();
    const candidates = [];

    // 1. シート名キーワード優先
    (schemaDef.sheetKeywords || []).forEach(kw => {
      const target = normHeader(kw);
      sheets.forEach(sh => {
        if (normHeader(sh.getName()).includes(target) && !candidates.includes(sh)) {
          candidates.push(sh);
        }
      });
    });

    // 2. URLのgid指定シート
    if (gid !== null) {
      const byGid = sheets.find(sh => sh.getSheetId() === gid);
      if (byGid && !candidates.includes(byGid)) candidates.push(byGid);
    }

    // 3. 残りの全シートもフォールバック対象に追加
    sheets.forEach(sh => {
      if (!candidates.includes(sh)) candidates.push(sh);
    });

    for (const sh of candidates) {
      const layout = locateHeaderAndColumns(sh, schemaDef);
      if (layout) {
        return { ok: true, ss, sheet: sh, sheetName: sh.getName(), layout };
      }
    }
    return {
      ok: false,
      reason: `必須列を持つシートが見つかりませんでした（候補シート: ${sheets.map(s => s.getName()).join(', ')}）`
    };
  }

  /**
   * 年度・期に応じた動的シート（常勤・定期非常勤・時給）を特定し列構造も検証して返す
   */
  function resolvePeriodMaster(urlOrId, kind, fiscalYear, term, schemaDef) {
    const { spreadsheetId } = UtilText.parseSpreadsheetUrl(urlOrId);
    if (!spreadsheetId) {
      return { ok: false, reason: 'URLが未設定または不正です' };
    }
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const targetSheet = findDynamicPeriodSheet(ss, kind, fiscalYear, term);
    if (!targetSheet) {
      const allNames = ss.getSheets().map(s => s.getName()).join(', ');
      return {
        ok: false,
        reason: `${fiscalYear}年度（${term}）に対応するシートが見つかりません（既存シート: ${allNames}）`
      };
    }
    const layout = locateHeaderAndColumns(targetSheet, schemaDef);
    if (!layout) {
      return {
        ok: false,
        reason: `シート「${targetSheet.getName()}」内に必須見出し列が見つかりませんでした`
      };
    }
    return { ok: true, ss, sheet: targetSheet, sheetName: targetSheet.getName(), layout };
  }

  return Object.freeze({
    locateHeaderAndColumns,
    resolveGeneralMaster,
    resolvePeriodMaster
  });
})();