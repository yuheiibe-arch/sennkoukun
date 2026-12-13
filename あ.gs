/**
 * GASエディタから実行：findActiveInvitedDoctor の定義と、499767 の医師データ構造を確認する
 */
function debugDoctor499767() {
  if (typeof findActiveInvitedDoctor === 'function') {
    Logger.log('=== findActiveInvitedDoctor ===');
    Logger.log(findActiveInvitedDoctor.toString().slice(0, 2000));
    try {
      const doc = findActiveInvitedDoctor('499767');
      Logger.log('=== doctor(499767) keys & values ===');
      Logger.log(JSON.stringify(doc, null, 2));
    } catch (e) {
      Logger.log('findActiveInvitedDoctor("499767") 実行エラー: ' + e.message);
    }
  } else {
    Logger.log('findActiveInvitedDoctor が未定義です。');
  }
}