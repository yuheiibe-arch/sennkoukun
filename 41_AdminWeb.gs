/**
 * 役割: 管理者ワークベンチの別タブURL生成・医師案内用の本番公開URL(/exec)取得・専用キー認証・ダッシュボード補助
 * 依存: 00_Config.gs, 10_Repo_SheetInit.gs, 10_Repo_Entry.gs, 30_Svc_Slots.gs
 */
const AdminWeb = (() => {
  const PROP_KEY = 'CAPS_ADMIN_WEB_KEY_V1';
  const PROP_CUSTOM_EXEC_URL = 'CAPS_ADMIN_EXEC_URL_V1';

  const DEAD_DEPLOY_IDS = [
    'AKfycbzmikrnvhEQJBUrnA8VKaEwW0ULOY6n1LkisFr58B90JfNidjk'
  ];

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

  /** URLからクエリを除去し、外部医師も開ける標準パス（/macros/s/.../exec）へ正規化する */
  function toPublicExecUrl(rawUrl) {
    let u = String(rawUrl || '').trim();
    if (!u) return '';
    u = u.split('?')[0].trim();
    // ドメイン制限パス（/a/macros/mnys.jp/s/ または /a/mnys.jp/macros/s/）を外部アクセス可能な /macros/s/ に統一
    u = u.replace(/^https:\/\/script\.google\.com\/a\/macros\/[^\/]+\/s\//i, 'https://script.google.com/macros/s/');
    u = u.replace(/^https:\/\/script\.google\.com\/a\/[^\/]+\/macros\/s\//i, 'https://script.google.com/macros/s/');
    return u;
  }

  function isDevUrl(url) {
    return /\/dev$/i.test(String(url || '').split('?')[0].trim());
  }

  function isDeadDeployUrl(url) {
    const s = String(url || '');
    return DEAD_DEPLOY_IDS.some(id => s.indexOf(id) !== -1);
  }

  function getSavedExecUrl() {
    const raw = String(PropertiesService.getScriptProperties().getProperty(PROP_CUSTOM_EXEC_URL) || '').trim();
    const clean = toPublicExecUrl(raw);
    if (isDeadDeployUrl(clean) || isDevUrl(clean)) return '';
    return clean;
  }

  function saveCustomExecUrl(rawUrl) {
    const clean = toPublicExecUrl(rawUrl);
    if (!clean) {
      PropertiesService.getScriptProperties().deleteProperty(PROP_CUSTOM_EXEC_URL);
      return { ok: true, url: getAdminUrl() };
    }
    if (!/^https:\/\/script\.google\.com\/macros\/s\/[^\/]+\/exec$/i.test(clean)) {
      throw new Error('末尾が「/dev」のテストURLは医師が開けません。「デプロイ → デプロイを管理」にある末尾が「/exec」のウェブアプリURLを入力してください。');
    }
    if (isDeadDeployUrl(clean)) {
      throw new Error('このデプロイIDは無効化されているため使用できません。「デプロイ → 新しいデプロイ」で発行した /exec URLを指定してください。');
    }
    PropertiesService.getScriptProperties().setProperty(PROP_CUSTOM_EXEC_URL, clean);
    return { ok: true, url: getAdminUrl() };
  }

  function resolveBaseWebAppUrl() {
    const saved = getSavedExecUrl();
    if (saved) return saved;

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss && typeof RepoSheetInit !== 'undefined') {
        const cfg = RepoSheetInit.readSettingsMap(ss);
        const fromSheet = toPublicExecUrl(cfg['URL_Webアプリ'] || cfg['WebアプリURL'] || '');
        if (/^https:\/\/script\.google\.com\/macros\/s\/[^\/]+\/exec$/i.test(fromSheet) && !isDeadDeployUrl(fromSheet)) {
          return fromSheet;
        }
      }
    } catch (e) {}

    try {
      const autoUrl = toPublicExecUrl(ScriptApp.getService().getUrl() || '');
      if (autoUrl && !isDeadDeployUrl(autoUrl) && !isDevUrl(autoUrl)) {
        return autoUrl;
      }
    } catch (e) {}

    return '';
  }

  /** 招待案内メールに記載する医師応募画面のベースURL（必ず /exec の公開URLのみを返し、/dev は絶対に返さない） */
  function getApplicantUrl() {
    return resolveBaseWebAppUrl();
  }

  function getAdminUrl() {
    const baseUrl = resolveBaseWebAppUrl();
    if (!baseUrl) return '';
    const key = getOrCreateKey();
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
      mode: mode || 'webapp',
      adminKey: getOrCreateKey(),
      adminUrl: getAdminUrl(),
      applicantUrl: getApplicantUrl()
    };
  }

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
        <p>スプレッドシートのメニュー「先行応募管理」から開くか、管理者アクセスキーを入力してください。</p>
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
      return buildKeyGateHtml(resolveBaseWebAppUrl());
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
    const savedBase = getSavedExecUrl();
    const warnNoUrl = !url
      ? '<div style="background:#FEF2F2;border:1px solid #F87171;color:#991B1B;padding:8px 10px;border-radius:6px;font-weight:700;margin-bottom:10px;">⚠️ まだ本番公開URL（.../exec）が登録されていません。下の欄に「デプロイを管理」のウェブアプリURL（/exec）を貼り付けて「保存」してください。</div>'
      : '';

    const html = `<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">
      <style>
        body { font-family: 'Hiragino Kaku Gothic ProN', Meiryo, sans-serif; margin: 0; padding: 12px 14px; font-size: 12.5px; color: #1E293B; line-height: 1.55; }
        .btn-main { display: inline-block; background: #0284C7; color: #FFFFFF; text-decoration: none; font-weight: 800; padding: 10px 20px; border-radius: 8px; font-size: 13.5px; }
        .btn-main.disabled { opacity: 0.45; pointer-events: none; }
        .btn-save { background: #334155; color: #FFFFFF; border: none; font-weight: 700; padding: 6px 12px; border-radius: 6px; cursor: pointer; font-size: 11.5px; white-space: nowrap; }
        .inp { width: 100%; box-sizing: border-box; padding: 6px 8px; border: 1px solid #CBD5E1; border-radius: 6px; font-size: 11.5px; background: #F8FAFC; }
        .fix-box { margin-top: 14px; padding-top: 10px; border-top: 1px dashed #CBD5E1; }
      </style></head><body>
      ${warnNoUrl}
      <div style="margin-bottom:12px;">
        <a id="openTabLink" href="${url || '#'}" target="_blank" rel="noopener" class="btn-main ${url ? '' : 'disabled'}"
           onclick="setTimeout(function(){google.script.host.close();}, 400)">↗ 管理者ワークベンチを別タブ（全画面）で開く</a>
      </div>

      <div style="font-size:11px;color:#475569;font-weight:700;margin-bottom:3px;">管理者専用URL（ブックマーク可）：</div>
      <input id="curUrlInp" class="inp" type="text" readonly value="${url}" onclick="this.select()">

      <div class="fix-box">
        <div style="font-size:11px;color:#64748B;margin-bottom:5px;">※本番公開用URL（末尾 <code>/exec</code>）をここに登録すると、招待案内メールの応募URLにも自動で反映されます（<code>/dev</code> は登録不可）：</div>
        <div style="display:flex;gap:6px;">
          <input id="customExecInp" class="inp" style="background:#FFFFFF;" type="text" value="${savedBase}" placeholder="https://script.google.com/macros/s/....../exec">
          <button type="button" class="btn-save" onclick="saveExec()">保存</button>
        </div>
        <div id="saveMsg" style="font-size:11px;color:#0F766E;font-weight:700;margin-top:4px;"></div>
      </div>

      <script>
        function saveExec() {
          const val = document.getElementById('customExecInp').value.trim();
          const msg = document.getElementById('saveMsg');
          msg.style.color = '#475569';
          msg.textContent = '保存中...';
          google.script.run
            .withSuccessHandler(res => {
              document.getElementById('curUrlInp').value = res.url;
              const link = document.getElementById('openTabLink');
              link.href = res.url || '#';
              link.classList.toggle('disabled', !res.url);
              msg.style.color = '#0F766E';
              msg.textContent = '✅ 本番URL（/exec）を保存しました。招待メールのURLもこれに更新されます。';
            })
            .withFailureHandler(err => {
              msg.style.color = '#B91C1C';
              msg.textContent = 'エラー: ' + (err.message || err);
            })
            .admin_saveCustomExecUrl(val);
        }
      </script></body></html>`;

    const out = HtmlService.createHtmlOutput(html).setWidth(560).setHeight(280);
    SpreadsheetApp.getUi().showModalDialog(out, '🌐 管理者ワークベンチ（Webアプリ全画面）');
  }

  return Object.freeze({
    getOrCreateKey,
    rotateKey,
    normalizeGasWebAppUrl: toPublicExecUrl,
    saveCustomExecUrl,
    getApplicantUrl,
    getAdminUrl,
    assertAdminAccess,
    getClientInit,
    getDashboardMeta,
    doGetAdmin,
    showUrlLauncherDialog
  });
})();