/**
 * 役割: GASの setFaviconUrl 制約（公開HTTPS・PNG終端必須）を満たす「先行応募」筆丸アイコンPNGを配信・キャッシュする
 * 依存: 00_Config.gs
 */
const UtilFavicon = (() => {
  const PROP_FAVICON_URL_V2 = 'CAPS_SENKO_FAVICON_URL_V2';
  const PROP_FAVICON_URL_V1 = 'CAPS_SENKO_FAVICON_URL';
  const PROP_FAVICON_FILE_ID = 'CAPS_SENKO_FAVICON_FILE_ID_V2';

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

  function toGasCompatiblePngUrl(fileId) {
    const cleanId = String(fileId || '').trim();
    if (!cleanId) return '';
    return `https://drive.google.com/thumbnail?id=${cleanId}&sz=w128#.png`;
  }

  /** Drive共有制限や初期未セットアップ時でも外部ブラウザから直接表示できるHTTPS PNG URL */
  function buildDirectHttpsPngUrl() {
    const cfg = {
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
    };
    return `https://quickchart.io/chart?w=128&h=128&bkg=%23FFFFFF&f=png&c=${encodeURIComponent(JSON.stringify(cfg))}#.png`;
  }

  function generateAndSavePublicFavicon() {
    const svg = buildSenkoBrushSvg();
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

    if (chartResp.getResponseCode() !== 200 || chartResp.getBlob().getBytes().length <= 200) {
      throw new Error('ファビコンPNG画像の生成通信に失敗しました（HTTP ' + chartResp.getResponseCode() + '）。');
    }

    const pngBlob = chartResp.getBlob().setName('senko_entry_favicon_128.png');
    const props = PropertiesService.getScriptProperties();
    const oldId = props.getProperty(PROP_FAVICON_FILE_ID);
    if (oldId) {
      try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {}
    }

    const file = DriveApp.createFile(pngBlob);
    let isAnyonePublic = false;
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      isAnyonePublic = true;
    } catch (shareErr) {
      try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    }

    const fileId = file.getId();
    // Workspaceポリシーで外部公開が禁止されている場合はログイン不要の直接HTTPS PNG URLを採用
    const publicUrl = isAnyonePublic ? toGasCompatiblePngUrl(fileId) : buildDirectHttpsPngUrl();
    props.setProperty(PROP_FAVICON_FILE_ID, fileId);
    props.setProperty(PROP_FAVICON_URL_V2, publicUrl);
    props.setProperty(PROP_FAVICON_URL_V1, publicUrl);

    return {
      ok: true,
      fileId,
      isAnyonePublic,
      faviconUrl: publicUrl,
      svgPreviewDataUrl: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
    };
  }

  function getFaviconUrlForHtmlOutput() {
    try {
      const props = PropertiesService.getScriptProperties();
      const saved = props.getProperty(PROP_FAVICON_URL_V2) || props.getProperty(PROP_FAVICON_URL_V1) || '';
      if (saved && /^https:\/\//i.test(saved)) return saved;
    } catch (e) {}

    const fallbackId = (typeof Config !== 'undefined' && Config.BRANDING && Config.BRANDING.FAVICON_FILE_ID)
      ? Config.BRANDING.FAVICON_FILE_ID
      : '';
    if (fallbackId) return toGasCompatiblePngUrl(fallbackId);

    return buildDirectHttpsPngUrl();
  }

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
    buildDirectHttpsPngUrl,
    generateAndSavePublicFavicon,
    getFaviconUrlForHtmlOutput,
    applyToHtmlOutput
  });
})();

function setup_generateSenkoFavicon() {
  const res = UtilFavicon.generateAndSavePublicFavicon();
  Logger.log('ファビコン生成完了: ' + res.faviconUrl);
  return res;
}