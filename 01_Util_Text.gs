/**
 * 役割: 文字列正規化（NFKC）、URL整形、都道府県ラベル変換などの純粋関数群（データハードコード禁止）
 * 依存するファイル: 00_Config.gs
 */
const UtilText = (() => {
  /** 全半角・空白・括弧を統一した比較用キー文字列に変換する */
  function normalizeKey(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .normalize('NFKC')
      .replace(/\s+/g, '')
      .replace(/[【】\[\]「」『』()（）]/g, '')
      .trim();
  }

  /** 表示・保存用にNFKC正規化と前後空白除去を行う */
  function cleanText(str) {
    if (str === null || str === undefined) return '';
    return String(str).normalize('NFKC').trim();
  }

  /** Googleサイト等のURLから ?authuser=0 等の不要パラメータを除去する */
  function cleanAccessUrl(url) {
    const s = cleanText(url);
    if (!s || !/^https?:\/\//i.test(s)) return '';
    return s
      .replace(/([?&])authuser=\d+&?/gi, '$1')
      .replace(/[?&]$/, '');
  }

  /** 拠点グループ名を医師画面表示用の都道府県名（関東第一/第二 → 東京）に変換する */
  function toPrefectureLabel(groupName) {
    const g = cleanText(groupName);
    return Config.RULES.GROUP_TO_PREF[g] || g || 'その他';
  }

  /** スプレッドシートURLまたはID文字列から { spreadsheetId, gid } を抽出する */
  function parseSpreadsheetUrl(urlOrId) {
    const s = cleanText(urlOrId);
    if (!s) return { spreadsheetId: '', gid: null };
    const idMatch = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    const spreadsheetId = idMatch ? idMatch[1] : (/^[a-zA-Z0-9-_]{20,}$/.test(s) ? s : '');
    const gidMatch = s.match(/[#&?]gid=(\d+)/);
    const gid = gidMatch ? Number(gidMatch[1]) : null;
    return { spreadsheetId, gid };
  }

  return Object.freeze({
    normalizeKey,
    cleanText,
    cleanAccessUrl,
    toPrefectureLabel,
    parseSpreadsheetUrl
  });
})();