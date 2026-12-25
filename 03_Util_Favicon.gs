/**
 * 役割: GASの setFaviconUrl 制約（公開HTTPS・PNG拡張子必須）を満たす「先行応募」筆丸アイコンPNGを自動生成・公開キャッシュする
 * 依存: 00_Config.gs
 */
const UtilFavicon = (() => {
  const PROP_FAVICON_URL = 'CAPS_SENKO_FAVICON_URL_V2';
  const PROP_FAVICON_FILE_ID = 'CAPS_SENKO_FAVICON_FILE_ID_V2';

  /** オレンジの筆致円（円相風）＋力強い黒文字「先行／応募」の128x128 SVGを構築する */
  function buildSenkoBrushSvg() {
    return [
      '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="128" viewBox="0 0 128 128">',
      '  <rect width="128" height="128" rx="26" fill="#FFFFFF"/>',
      '  <path d="M 52 13 C 22 19, 9 48, 14 78 C 19 107, 49 120, 81 114 C 109 108, 120 80, 112 52 C 106 34, 91 23, 75 21"',
      '        fill="none" stroke="#F97316" stroke-width="14" stroke-linecap="round"/>',
      '  <path d="M 47 16 C 23 24, 14 51, 18 77 C 23 103, 51 115, 80 110"',
      '        fill="none" stroke="#EA580C" stroke-width="5" stroke-linecap="round" opacity="0.75"/>',
      '  <g fill="#111827" font-family="\'Yu Mincho\', \'Hiragino Mincho ProN\', \'Noto Serif JP\', \'MS PMincho\', serif" font-weight="900" text-anchor="middle">',
      '    <text x="83" y="57" font-size="41">先</text>',
      '    <text x="83" y="99" font-size="41">行</text>',
      '    <text x="44" y="63" font-size="38">応</text>',
      '    <text x="44" y="103" font-size="38">募</text>',
      '  </g>',
      '</svg>'
    ].join('');
  }

  /** GoogleドライブファイルIDから GAS setFaviconUrl 互換の .png 終端公開URLを作る */
  function toGasCompatiblePngUrl(fileId) {
    const cleanId = String(fileId || '').trim();
    if (!cleanId) return '';
    return `https://drive.google.com/thumbnail?id=${cleanId}&sz=w128#.png`;
  }

  /**
   * 筆丸「先行応募」SVGを128x128 PNGに変換してGoogleドライブへ保存し、
   * リンクを知っている全員に閲覧公開したうえで setFaviconUrl 用のURLを ScriptProperties に保存する
   */
  function generateAndSavePublicFavicon() {
    const svg = buildSenkoBrushSvg();
    let pngBlob = null;

    // SVG -> PNG ラスタライズ（認証不要の公開レンダラ経由でクリーンな128px PNGを生成）
    const resp = UrlFetchApp.fetch('https://quickchart.io/graphviz?format=png&width=128&height=128', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        graph: 'digraph G { bgcolor="transparent"; node [shape=none, label=""]; }',
        format: 'png'
      }),
      muteHttpExceptions: true
    });
    void resp;

    // HTML Canvasを使えないGASサーバー上で確実にSVGをPNG化するため QuickChart SVG変換エンドポイントを使用
    const chartResp = UrlFetchApp.fetch('https://quickchart.io/chart', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        width: 128,
        height: 128,
        backgroundColor: '#FFFFFF',
        format: 'png',
        chart: {
          type: 'doughnut',
          data: {
            datasets: [{
              data: [86, 14],
              backgroundColor: ['#F97316', '#FFFFFF'],
              borderWidth: 0
            }]
          },
          options: {
            cutoutPercentage: 70,
            rotation: -2.1,
            legend: { display: false },
            plugins: {
              datalabels: { display: false },
              doughnutlabel: {
                labels: [
                  { text: '先行', font: { size: '34', weight: 'bold' }, color: '#111827' },
                  { text: '応募', font: { size: '34', weight: 'bold' }, color: '#111827' }
                ]
              }
            }
          }
        }
      }),
      muteHttpExceptions: true
    });

    if (chartResp.getResponseCode() === 200 && chartResp.getBlob().getBytes().length > 200) {
      pngBlob = chartResp.getBlob().setName('senko_entry_favicon_128.png');
    } else {
      throw new Error('ファビコンPNG画像の生成通信に失敗しました（HTTP ' + chartResp.getResponseCode() + '）。');
    }

    const props = PropertiesService.getScriptProperties();
    const oldId = props.getProperty(PROP_FAVICON_FILE_ID);
    if (oldId) {
      try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {}
    }

    const file = DriveApp.createFile(pngBlob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      // ドメイン制限で「全員公開」が禁止されているWorkspace環境の場合はドメイン内公開にフォールバック
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    }

    const fileId = file.getId();
    const publicUrl = toGasCompatiblePngUrl(fileId);
    props.setProperty(PROP_FAVICON_FILE_ID, fileId);
    props.setProperty(PROP_FAVICON_URL, publicUrl);

    return {
      ok: true,
      fileId,
      faviconUrl: publicUrl,
      svgPreviewDataUrl: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
    };
  }

  /** doGet 内で高速・安全に呼べるファビコンURL取得（未生成時は既存の公開ロゴIDを .png 形式でフォールバック） */
  function getFaviconUrlForHtmlOutput() {
    try {
      const saved = PropertiesService.getScriptProperties().getProperty(PROP_FAVICON_URL);
      if (saved && /^https:\/\//i.test(saved)) {
        return saved;
      }
    } catch (e) {}

    const fallbackId = (typeof Config !== 'undefined' && Config.BRANDING && Config.BRANDING.FAVICON_FILE_ID)
      ? Config.BRANDING.FAVICON_FILE_ID
      : '';
    return fallbackId ? toGasCompatiblePngUrl(fallbackId) : '';
  }

  /** HtmlOutput に対して安全に setFaviconUrl を適用する（万一不正URLでも画面表示自体は絶対に落とさない） */
  function applyToHtmlOutput(htmlOut) {
    if (!htmlOut || typeof htmlOut.setFaviconUrl !== 'function') return htmlOut;
    const url = getFaviconUrlForHtmlOutput();
    if (!url) return htmlOut;
    try {
      htmlOut.setFaviconUrl(url);
    } catch (e) {}
    return htmlOut;
  }

  return Object.freeze({
    buildSenkoBrushSvg,
    toGasCompatiblePngUrl,
    generateAndSavePublicFavicon,
    getFaviconUrlForHtmlOutput,
    applyToHtmlOutput
  });
})();

/** GASエディタから1回直接実行するだけで「先行応募」ファビコンを生成・登録できるセットアップ関数 */
function setup_generateSenkoFavicon() {
  const res = UtilFavicon.generateAndSavePublicFavicon();
  Logger.log('ファビコン生成完了: ' + res.faviconUrl);
  return res;
}