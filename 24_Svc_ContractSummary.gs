/**
 * 役割: 医師個人の契約データ解決（当該年度の医師情報シート優先 → なければ移行シート）と、
 *       医師画面表示用の契約シフト構造化データの生成
 * 依存: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Doctor.gs
 */
const SvcContractSummary = (() => {
  const SRC_CACHE_PREFIX = 'DOC_CONTRACT_SRC_V2_';
  const CACHE_TTL_SEC = 900;

  function normalizeMedId(val) {
    return String(val === null || val === undefined ? '' : val)
      .normalize('NFKC')
      .replace(/\.0+$/, '')
      .replace(/[^0-9]/g, '')
      .replace(/^0+/, '');
  }

  function loadRecordsForUrlCached(url, period) {
    const ssId = UtilText.parseSpreadsheetUrl(url).spreadsheetId;
    if (!ssId) return [];
    const cache = CacheService.getScriptCache();
    const key = `${SRC_CACHE_PREFIX}${period.fiscalYear}_${period.term}_${ssId.slice(0, 12)}`;
    try {
      const hit = cache.get(key);
      if (hit) {
        const parsed = JSON.parse(hit);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (e) {}

    const res = RepoDoctor.loadDoctorShiftRecords(period, undefined, { overrideUrl: url });
    const records = res.records || [];
    try {
      const json = JSON.stringify(records);
      if (json.length < 95000) cache.put(key, json, CACHE_TTL_SEC);
    } catch (e) {}
    return records;
  }

  function filterValidForDoctor(records, normLic, period) {
    return (records || []).filter(r => {
      if (normalizeMedId(r.licenseNo) !== normLic) return false;
      const joinOk = !r.joinDate || r.joinDate <= period.endYmd;
      const leaveOk = !r.leaveDate || r.leaveDate >= period.startYmd;
      return joinOk && leaveOk;
    });
  }

  /**
   * 1. 当該年度の「医師情報」シート（Config.DEFAULT_URLS.DOCTOR_INFO）を最優先で照会
   * 2. 該当がない場合は設定シートの参照URLおよび「移行シート」（Config.DEFAULT_URLS.MIGRATION_2027）へフォールバック
   */
  function resolveMatchedDoctorRecords(normLic, period, ssOpt) {
    if (!normLic || !period) return [];
    const primaryUrl = Config.DEFAULT_URLS.DOCTOR_INFO;
    const primaryId = UtilText.parseSpreadsheetUrl(primaryUrl).spreadsheetId;

    const primaryHits = filterValidForDoctor(loadRecordsForUrlCached(primaryUrl, period), normLic, period);
    if (primaryHits.length > 0) {
      return primaryHits;
    }

    const urls = RepoDoctor.getDoctorInfoUrlsByArea(ssOpt);
    const fallbackUrls = [urls.kantoUrl, urls.kansaiUrl, Config.DEFAULT_URLS.MIGRATION_2027];
    const visitedIds = new Set([primaryId]);

    for (let i = 0; i < fallbackUrls.length; i++) {
      const u = fallbackUrls[i];
      const id = UtilText.parseSpreadsheetUrl(u).spreadsheetId;
      if (!id || visitedIds.has(id)) continue;
      visitedIds.add(id);

      const hits = filterValidForDoctor(loadRecordsForUrlCached(u, period), normLic, period);
      if (hits.length > 0) return hits;
    }
    return [];
  }

  function normalizeRuleWord(val) {
    const s = String(val || '').normalize('NFKC').trim();
    if (!s || s === '-' || s === 'ー') return '';
    if (/(なし|無|休|×|不可)/.test(s)) return '勤務なし';
    if (/(あり|有|勤|○|◯|可)/.test(s)) return '勤務あり';
    return '';
  }

  function buildContractBlocks(matchedRecords, period) {
    const allBlocks = [];
    const defaultPeriodText = period
      ? `${UtilDate.toSlashYmd(period.startYmd)}～${UtilDate.toSlashYmd(period.endYmd)}`
      : '';

    (matchedRecords || []).forEach(rec => {
      const raw = String(rec.displayNote || rec.note || '').trim();
      const colHol = normalizeRuleWord(rec.holidayRule);
      const colYe = normalizeRuleWord(rec.yearEndRule);

      if (!raw) {
        if (rec.mainDuty || rec.empType === '常勤') {
          const holTxt = colHol ? `祝日：${colHol}` : '';
          const yeTxt = colYe ? `年末年始：${colYe}` : '';
          const footer = (holTxt || yeTxt) ? `（${[holTxt, yeTxt].filter(Boolean).join('／')}）` : '';
          allBlocks.push({
            empType: rec.empType || '',
            sourceSheet: rec.sourceSheet || '',
            periodText: defaultPeriodText,
            startYmd: period ? period.startYmd : '0000-01-01',
            endYmd: period ? period.endYmd : '9999-12-31',
            lines: [{ base: rec.mainDuty || '所属拠点', detail: 'ご契約シフト（シフト表による）' }],
            holidayText: holTxt,
            yearEndText: yeTxt,
            footerText: footer
          });
        }
        return;
      }

      const lines = raw.split(/\r?\n/).map(l => String(l || '').normalize('NFKC').trim()).filter(Boolean);
      const periodRe = /^(\d{4}[\/\.\-年]\d{1,2}[\/\.\-月]\d{1,2}日?)\s*[～~〜\-－−ー]\s*(\d{4}[\/\.\-年]\d{1,2}[\/\.\-月]\d{1,2}日?)?$/;

      let cur = null;
      const pushCur = () => {
        if (!cur || (cur.lines.length === 0 && !cur.periodText)) return;
        const hTxt = cur.holidayText || (colHol ? `祝日：${colHol}` : '');
        const yTxt = cur.yearEndText || (colYe ? `年末年始：${colYe}` : '');
        cur.holidayText = hTxt;
        cur.yearEndText = yTxt;
        cur.footerText = (hTxt || yTxt) ? `（${[hTxt, yTxt].filter(Boolean).join('／')}）` : '';
        if (!cur.periodText) cur.periodText = defaultPeriodText;
        allBlocks.push(cur);
      };

      lines.forEach(line => {
        if (!line.includes('【') && periodRe.test(line)) {
          pushCur();
          const m = line.match(periodRe);
          const sYmd = UtilDate.toYmd(m[1]) || '0000-01-01';
          const eYmd = (m[2] && UtilDate.toYmd(m[2])) || '9999-12-31';
          cur = {
            empType: rec.empType || '',
            sourceSheet: rec.sourceSheet || '',
            periodText: line.replace(/\s+/g, ''),
            startYmd: sYmd,
            endYmd: eYmd,
            lines: [],
            holidayText: '',
            yearEndText: '',
            footerText: ''
          };
          return;
        }

        if (!cur) {
          cur = {
            empType: rec.empType || '',
            sourceSheet: rec.sourceSheet || '',
            periodText: defaultPeriodText,
            startYmd: '0000-01-01',
            endYmd: '9999-12-31',
            lines: [],
            holidayText: '',
            yearEndText: '',
            footerText: ''
          };
        }

        if (/祝日|年末年始/.test(line) && !/(\d{1,2}[:：]\d{2})/.test(line)) {
          const hm = line.match(/祝日\s*[:：]\s*([^\s／/）)]+)/);
          const ym = line.match(/年末年始\s*[:：]\s*([^\s／/）)]+)/);
          if (hm) {
            const hw = normalizeRuleWord(hm[1]);
            if (hw) cur.holidayText = `祝日：${hw}`;
          }
          if (ym) {
            const yw = normalizeRuleWord(ym[1]);
            if (yw) cur.yearEndText = `年末年始：${yw}`;
          }
          return;
        }

        if (/MQC|院外勤務/i.test(line)) return;

        const bm = line.match(/【([^】]+)】/);
        const baseName = bm ? UtilText.cleanText(bm[1]) : (rec.mainDuty || '');
        const detail = bm ? line.replace(bm[0], '').trim() : line;
        cur.lines.push({
          base: baseName,
          detail: detail.replace(/^[:：\s]+/, '')
        });
      });

      pushCur();
    });

    const overlapping = period
      ? allBlocks.filter(b => b.endYmd >= period.startYmd && b.startYmd <= period.endYmd && b.lines.length > 0)
      : allBlocks;
    const picked = overlapping.length > 0 ? overlapping : allBlocks.filter(b => b.lines.length > 0);

    const textParts = picked.map(b => {
      const body = b.lines.map(l => (l.base ? `【${l.base}】${l.detail}` : l.detail)).join('\n');
      return [b.periodText, body, b.footerText].filter(Boolean).join('\n');
    });

    return {
      blocks: picked,
      rawText: textParts.join('\n\n')
    };
  }

  return Object.freeze({
    resolveMatchedDoctorRecords,
    buildContractBlocks
  });
})();