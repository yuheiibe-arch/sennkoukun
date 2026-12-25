function once_exportGasBundle() {
  const scriptId = ScriptApp.getScriptId();
  const url = 'https://script.google.com/feeds/download/export?id=' + scriptId + '&format=json';

  const resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (resp.getResponseCode() !== 200) {
    throw new Error('エクスポート失敗 (HTTP ' + resp.getResponseCode() + '): ' + resp.getContentText().slice(0, 300));
  }

  const data = JSON.parse(resp.getContentText('UTF-8'));
  const cleanFiles = (data.files || []).filter(f => {
    // この書き出し用の一時スクリプト自身は除外する
    return String(f.source || '').indexOf('once_exportGasBundle') === -1;
  }).map(f => {
    // appsscript.json から一時追加した oauthScopes を除去してクリーンに戻す
    if (f.name === 'appsscript' && f.type === 'json') {
      try {
        const m = JSON.parse(f.source);
        delete m.oauthScopes;
        f.source = JSON.stringify(m, null, 2);
      } catch (e) {}
    }
    return { name: f.name, type: f.type, source: f.source };
  });

  const fileName = 'senko_gas_bundle.json';
  // 同名の古いファイルがあればゴミ箱へ
  const oldFiles = DriveApp.getFilesByName(fileName);
  while (oldFiles.hasNext()) oldFiles.next().setTrashed(true);

  const out = DriveApp.createFile(fileName, JSON.stringify({ files: cleanFiles }, null, 2), MimeType.PLAIN_TEXT);
  console.log('✅ 全コード書き出し成功！ ファイル数: ' + cleanFiles.length + ' 件');
  console.log('マイドライブ直下に「' + out.getName() + '」を作成しました。PCにダウンロードしてください。');
  console.log('内訳:', cleanFiles.map(f => f.name + '(' + f.type + ')').join(', '));
}