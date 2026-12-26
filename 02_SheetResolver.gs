/**
 * 役割: 外部／ミラースプレッドシートの対象シート（年度・期・エリアタグに応じた動的解決）と見出し行・列位置の自動特定
 * 依存するファイル: 00_Config.gs, 01_Util_Text.gs
 */
const SheetResolver = (() => {
  function normHeader(cell) {
    return String(cell || '').normalize('NFKC').replace(/[\r\n\s]+/g, '').trim();
  }

  function extractAreaTagFromUrl(urlOrId) {
    const s = String(urlOrId || '');
    const m = s.match(/[#&?]area=([^&#]+)/i);
    if (!m) return '';
    try {
      const dec = decodeURIComponent(m[1]).trim();
      if (dec === '関西' || dec.toUpperCase() === 'KANSAI') return '関西';
      if (dec === '関東' || dec.toUpperCase() === 'KANTO') return '関東';
    } catch (e) {}
    return '';
  }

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
      const missingRequired = [];

      colKeys.forEach(key => {
        const spec = colSpecs[key];
        const excludes = (spec.exclude || []).map(normHeader);
        let foundIdx = -1;

        for (const kw of spec.match) {
          const target = normHeader(kw);
          foundIdx = rowNorm.findIndex(h => h && h === target && !excludes.some(ex => h.includes(ex)));
          if (foundIdx >= 0) break;
        }
        if (foundIdx < 0) {
          for (const kw of spec.match) {
            const target = normHeader(kw);
            foundIdx = rowNorm.findIndex(h => h && h.includes(target) && !excludes.some(ex => h.includes(ex)));
            if (foundIdx >= 0) break;
          }
        }

        if (foundIdx < 0 && key === 'note') {
          const restIdx = rowNorm.findIndex(h => h.includes('勤務備考') && h.includes('休憩'));
          if (restIdx > 0 && !rowNorm[restIdx - 1]) {
            foundIdx = restIdx - 1;
          } else if (restIdx >= 0) {
            foundIdx = restIdx;
          }
        }

        if (foundIdx >= 0) {
          colMap[key] = foundIdx;
          matchedCount++;
        } else if (spec.required) {
          missingRequired.push(spec.match[0]);
        }
      });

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
            headerRowIndex: r,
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

  function findDynamicPeriodSheet(ss, kind, fiscalYear, term, areaTag) {
    const sheets = ss.getSheets();
    const fy = String(fiscalYear);
    const tm = String(term);
    const isNonContractSheet = n => /勤怠|出勤|テンプレート|文案|退避|紹介会社|調整リスト/.test(n);

    if (kind === 'DOCTOR_FULLTIME' || kind === 'DOCTOR_PARTTIME') {
      const matchRole = kind === 'DOCTOR_FULLTIME'
        ? (n => !isNonContractSheet(n) && n.includes('常勤') && !n.includes('非常勤') && n.includes(fy))
        : (n => !isNonContractSheet(n) && n.includes('定期非常勤') && n.includes(fy));

      if (areaTag === '関西' || areaTag === '関東') {
        const otherArea = areaTag === '関西' ? '関東' : '関西';
        const exactAreaHit = sheets.find(sh => {
          const n = normHeader(sh.getName());
          return matchRole(n) && n.includes(areaTag);
        });
        if (exactAreaHit) return exactAreaHit;

        return sheets.find(sh => {
          const n = normHeader(sh.getName());
          return matchRole(n) && !n.includes(otherArea);
        }) || null;
      }

      return sheets.find(sh => matchRole(normHeader(sh.getName()))) || null;
    }

    if (kind === 'WAGE_MASTER') {
      let hit = sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes(tm) && n.includes('時給');
      });
      if (hit) return hit;

      hit = sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes(tm);
      });
      if (hit) return hit;

      return sheets.find(sh => {
        const n = normHeader(sh.getName());
        return n.includes(fy) && n.includes('時給');
      }) || null;
    }

    return null;
  }

  function safeOpenSpreadsheet(spreadsheetId) {
    try {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (active && active.getId() === spreadsheetId) {
        return { ok: true, ss: active };
      }
    } catch (e) {}

    try {
      return { ok: true, ss: SpreadsheetApp.openById(spreadsheetId) };
    } catch (err) {
      return {
        ok: false,
        reason: `スプレッドシート(${spreadsheetId.slice(0, 10)}...)へのアクセス権限がないか未同期です（上の「① mnysへ更新請求 → ② 取込」または「ミラーURL一括適用」を実行してください）`
      };
    }
  }

  function resolveGeneralMaster(urlOrId, schemaDef) {
    const { spreadsheetId, gid } = UtilText.parseSpreadsheetUrl(urlOrId);
    if (!spreadsheetId) {
      return { ok: false, reason: 'URLが未設定です' };
    }
    const opened = safeOpenSpreadsheet(spreadsheetId);
    if (!opened.ok) {
      return { ok: false, reason: opened.reason };
    }
    const ss = opened.ss;
    const sheets = ss.getSheets();
    const candidates = [];

    (schemaDef.sheetKeywords || []).forEach(kw => {
      const target = normHeader(kw);
      sheets.forEach(sh => {
        if (normHeader(sh.getName()).includes(target) && !candidates.includes(sh)) {
          candidates.push(sh);
        }
      });
    });

    if (gid !== null) {
      const byGid = sheets.find(sh => sh.getSheetId() === gid);
      if (byGid && !candidates.includes(byGid)) candidates.push(byGid);
    }

    sheets.forEach(sh => {
      if (!candidates.includes(sh)) candidates.push(sh);
    });

    for (const sh of candidates) {
      if (/^退避_/.test(sh.getName())) continue;
      const layout = locateHeaderAndColumns(sh, schemaDef);
      if (layout) {
        return { ok: true, ss, sheet: sh, sheetName: sh.getName(), layout };
      }
    }
    return {
      ok: false,
      reason: `必須列を持つシートがまだありません（既存シート: ${sheets.map(s => s.getName()).join(', ')}）`
    };
  }

  function resolvePeriodMaster(urlOrId, kind, fiscalYear, term, schemaDef) {
    const { spreadsheetId } = UtilText.parseSpreadsheetUrl(urlOrId);
    if (!spreadsheetId) {
      return { ok: false, reason: 'URLが未設定です' };
    }
    const opened = safeOpenSpreadsheet(spreadsheetId);
    if (!opened.ok) {
      return { ok: false, reason: opened.reason };
    }
    const areaTag = extractAreaTagFromUrl(urlOrId);
    const ss = opened.ss;
    const targetSheet = findDynamicPeriodSheet(ss, kind, fiscalYear, term, areaTag);
    if (!targetSheet) {
      const areaNote = areaTag ? `[${areaTag}] ` : '';
      return {
        ok: false,
        reason: `${areaNote}${fiscalYear}年度（${term}）のシートが未取込です`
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
    extractAreaTagFromUrl,
    locateHeaderAndColumns,
    resolveGeneralMaster,
    resolvePeriodMaster
  });
})();