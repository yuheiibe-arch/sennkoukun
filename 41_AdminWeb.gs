/**
 * 役割: 管理者ワークベンチの別URL（Webアプリ全画面）配信・専用キー認証・ダッシュボード補助
 */
const AdminWeb = (() => {
  const PROP_KEY = 'CAPS_ADMIN_WEB_KEY_V1';

  function getOrCreateKey() {
    const props = PropertiesService.getScriptProperties();
    let key = props.getProperty(PROP_KEY);
    if (!key || key.length < 16) {
      key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().slice(0, 8);
      props.setProperty(PROP_KEY, key);
    }
    return key;
  }

  function rotateKey() {
    const props = PropertiesService.getScriptProperties();
    const key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().slice(0, 8);
    props.setProperty(PROP_KEY, key);
    return key;
  }

  function getAdminUrl() {
    const baseUrl = ScriptApp.getService().getUrl() || '';
    const key = getOrCreateKey();
    if (!baseUrl) return '';
    const sep = baseUrl.indexOf('?') === -1 ? '?' : '&';
    return `${baseUrl}${sep}view=admin&k=${encodeURIComponent(key)}`;
  }

  function isAuthorizedSpreadsheetUser() {
    try {
      const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
      if (!email) return false;
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) return false;
      const owner = ss.getOwner();
      if (owner && String(owner.getEmail() || '').toLowerCase() === email) return true;
      const editors = ss.getEditors() || [];
      return editors.some(u => String(u.getEmail() || '').toLowerCase() === email);
    } catch (err) {
      return false;
    }
  }

  function assertAdminAccess(clientKey) {
    const expected = getOrCreateKey();
    if (clientKey && String(clientKey) === expected) return true;
    if (isAuthorizedSpreadsheetUser()) return true;
    throw new Error('管理者権限が確認できませんでした。スプレッドシートの「先行応募管理」メニューから管理者URLを開き直してください。');
  }

  function getClientInit(mode) {
    return {
      mode: mode || 'dialog',
      adminKey: getOrCreateKey(),
      adminUrl: getAdminUrl()
    };
  }

  /**
   * 拠点アクセスシートの並び順と、年度別の招待案内人数（エリア別）を取得する
   */
  function getDashboardMeta() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const accessOrderMap = {};
    let accessIdx = 0;

    try {
      const accSh = ss.getSheetByName((typeof Config !== 'undefined' && Config.SHEETS && Config.SHEETS.ACCESS) || '拠点アクセス');
      if (accSh && accSh.getLastRow() >= 2) {
        const vals = accSh.getDataRange().getDisplayValues();
        const headers = vals[0].map(h => String(h || '').trim());
        const baseCol = Math.max(0, headers.findIndex(h => /拠点|クリニック|施設/.test(h)));
        const deptCol = headers.findIndex(h => /診療科|科/.test(h));
        for (let r = 1; r < vals.length; r++) {
          const bName = String(vals[r][baseCol] || '').trim();
          const dName = deptCol >= 0 ? String(vals[r][deptCol] || '').trim() : '';
          if (!bName) continue;
          const normB = bName.replace(/\s+/g, '');
          if (accessOrderMap[normB] === undefined) accessOrderMap[normB] = accessIdx++;
          if (dName) {
            const fullKey = `${normB}（${dName}）`;
            if (accessOrderMap[fullKey] === undefined) accessOrderMap[fullKey] = accessIdx++;
          }
        }
      }
    } catch (e) {}

    const invitedByYearArea = {};
    try {
      if (typeof RepoEntry !== 'undefined' && typeof RepoEntry.getInvitedDoctors === 'function') {
        const invited = RepoEntry.getInvitedDoctors(ss) || [];
        const ctx = (typeof SvcSlots !== 'undefined' && typeof SvcSlots.getCurrentContext === 'function')
          ? SvcSlots.getCurrentContext(ss)
          : null;
        const defaultFy = (ctx && ctx.period && ctx.period.fiscalYear) ? String(ctx.period.fiscalYear) : String(new Date().getFullYear());

        invited.forEach(doc => {
          const fy = String(doc.fiscalYear || doc.year || defaultFy).trim() || defaultFy;
          const area = String(doc.pref || doc.area || 'その他').trim() || 'その他';
          if (!invitedByYearArea[fy]) invitedByYearArea[fy] = {};
          if (!invitedByYearArea[fy][area]) invitedByYearArea[fy][area] = new Set();
          invitedByYearArea[fy][area].add(String(doc.licenseNo || doc.name || Math.random()));
        });
      }
    } catch (e) {}

    const invitedCountsByYearArea = {};
    Object.keys(invitedByYearArea).forEach(fy => {
      invitedCountsByYearArea[fy] = {};
      Object.keys(invitedByYearArea[fy]).forEach(area => {
        invitedCountsByYearArea[fy][area] = invitedByYearArea[fy][area].size;
      });
    });

    return {
      accessOrderMap,
      invitedCountsByYearArea
    };
  }

  function buildKeyGateHtml(baseUrl) {
    const cleanBase = String(baseUrl || '').replace(/[?&]$/, '');
    const html = `<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">
      <meta name="viewport" content="width=device-width,initial-scale=1">
      <title>管理者認証 - 先行応募ワークベンチ</title>
      <style>
        body{margin:0;font-family:'Hiragino Kaku Gothic ProN','Yu Gothic',Meiryo,sans-serif;background:#0F172A;color:#0F172A;display:flex;align-items:center;justify-content:center;min-height:100vh;padding:16px;}
        .box{background:#FFF;max-width:440px;width:100%;padding:28px;border-radius:14px;box-shadow:0 20px 40px rgba(0,0,0,0.35);}
        h1{margin:0 0 8px;font-size:18px;color:#0F172A;}
        p{margin:0 0 16px;font-size:13px;color:#475569;line-height:1.6;}
        input{width:100%;box-sizing:border-box;padding:10px 12px;border:1.5px solid #CBD5E1;border-radius:8px;font-size:13px;margin-bottom:14px;}
        a.btn{display:block;text-align:center;background:#0284C7;color:#FFF;text-decoration:none;padding:11px;border-radius:8px;font-weight:700;font-size:14px;}
        a.btn.disabled{opacity:0.45;pointer-events:none;}
      </style></head><body>
      <div class="box">
        <h1>先行応募 管理者ワークベンチ</h1>
        <p>スプレッドシートのメニュー「0. 🌐 管理者ワークベンチをWeb全画面で開く」から発行された専用URL、またはアクセスキーを入力してください。</p>
        <input id="kInp" type="password" placeholder="管理者アクセスキーを入力" oninput="syncLink()">
        <a id="goBtn" class="btn disabled" target="_top" href="#">認証してワークベンチを開く</a>
      </div>
      <script>
        const base = ${JSON.stringify(cleanBase)};
        function syncLink() {
          const v = document.getElementById('kInp').value.trim();
          const btn = document.getElementById('goBtn');
          if (!v) { btn.classList.add('disabled'); btn.href = '#'; return; }
          btn.classList.remove('disabled');
          const sep = base.indexOf('?') === -1 ? '?' : '&';
          btn.href = (base || window.location.pathname) + sep + 'view=admin&k=' + encodeURIComponent(v);
        }
      </script></body></html>`;
    return HtmlService.createHtmlOutput(html)
      .setTitle('管理者認証 - 先行応募ワークベンチ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  function doGetAdmin(e) {
    const suppliedKey = (e && e.parameter && e.parameter.k) ? String(e.parameter.k).trim() : '';
    const expectedKey = getOrCreateKey();
    if (suppliedKey !== expectedKey && !isAuthorizedSpreadsheetUser()) {
      return buildKeyGateHtml(ScriptApp.getService().getUrl() || '');
    }

    const tpl = HtmlService.createTemplateFromFile('dlg_admin');
    tpl.adminMode = 'webapp';
    return tpl.evaluate()
      .setTitle('先行応募 管理者ワークベンチ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  function showUrlLauncherDialog() {
    const url = getAdminUrl();
    const key = getOrCreateKey();
    const msgHtml = url
      ? `<div style="font-family:'Hiragino Kaku Gothic ProN',Meiryo,sans-serif;padding:6px 4px;font-size:13px;color:#1E293B;line-height:1.6;">
          <p style="margin:0 0 12px;">以下のボタンから、<strong>ブラウザの別タブ（フル画面）</strong>で管理者ワークベンチを開けます。開いたURLはブックマークして直接アクセス可能です。</p>
          <p style="margin:0 0 14px;">
            <a href="${url}" target="_blank" rel="noopener"
               style="display:inline-block;background:#0284C7;color:#FFFFFF;text-decoration:none;font-weight:700;padding:10px 18px;border-radius:8px;">
              ↗ 管理者ワークベンチを別タブ（全画面）で開く
            </a>
          </p>
          <div style="font-size:11.5px;color:#475569;margin-bottom:4px;font-weight:700;">管理者専用URL（外部共有厳禁）：</div>
          <input type="text" readonly value="${url}" onclick="this.select()"
                 style="width:100%;box-sizing:border-box;padding:7px 9px;border:1px solid #CBD5E1;border-radius:6px;font-size:11.5px;background:#F8FAFC;margin-bottom:8px;">
          <div style="font-size:11px;color:#64748B;">※変更反映時はGASの「デプロイ → デプロイを管理 → 新バージョン」で更新してください。</div>
        </div>`
      : `<div style="font-family:Meiryo,sans-serif;padding:8px;font-size:13px;color:#991B1B;">
          Webアプリの公開URLがまだ発行されていません。<br>GASエディタ右上の「デプロイ」→「新しいデプロイ」（種類：ウェブアプリ）を実行してから再度お試しください。<br><br>
          管理者アクセスキー：<code>${key}</code>
        </div>`;

    const out = HtmlService.createHtmlOutput(msgHtml).setWidth(520).setHeight(240);
    SpreadsheetApp.getUi().showModalDialog(out, '🌐 管理者ワークベンチ（WebアプリURL）');
  }

  return Object.freeze({
    getOrCreateKey,
    rotateKey,
    getAdminUrl,
    assertAdminAccess,
    getClientInit,
    getDashboardMeta,
    doGetAdmin,
    showUrlLauncherDialog
  });
})();