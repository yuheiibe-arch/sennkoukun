/**
 * 役割: GASエディタから直接実行してメール対象・中継API設定・生成文面を確認するデバッグ関数
 * （※ admin_createMailDrafts / admin_sendResultMails は 40_Menu.gs 側に一本化）
 * 依存するファイル: 30_Svc_Mail.gs
 */
function debug_checkMailTargetsAndRelay() {
  const res = SvcMail.getPendingMailTargets('');
  Logger.log('relayConfigured: %s / packages: %s', res.relayConfigured, res.packages.length);
  res.packages.forEach(p => {
    Logger.log('====================================');
    Logger.log('医師: %s <%s> | 採用:%s / 見送:%s', p.name, p.to, p.adoptedCount, p.rejectedCount);
    Logger.log('件名: %s', p.subject);
    Logger.log('本文:\n%s', p.body);
  });
  return res;
}

function debug_previewSingleMail(licenseNoOpt) {
  const res = SvcMail.getPendingMailTargets('');
  if (!res.packages || res.packages.length === 0) {
    Logger.log('送信対象のパッケージがありません。');
    return null;
  }
  const target = licenseNoOpt
    ? res.packages.find(p => String(p.licenseNo) === String(licenseNoOpt))
    : res.packages[0];
  if (!target) {
    Logger.log('指定ライセンス番号の対象が見つかりません: %s', licenseNoOpt);
    return null;
  }
  Logger.log('対象: %s <%s>', target.name, target.to);
  Logger.log('件名: %s', target.subject);
  Logger.log('本文:\n%s', target.body);
  return target;
}