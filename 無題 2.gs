/**
 * AdminWeb の認証チェック箇所と関連関数を特定する
 */
function debug_findAdminAuthCode() {
  const candidates = [
    'AdminWeb', 'WebApp', 'Code', 'Main', 'App', 'Auth',
    '50_AdminWeb', '40_AdminWeb', '20_AdminWeb', '99_AdminWeb', 'Admin'
  ];

  // グローバルに AdminWeb があればそのメソッド一覧を表示
  if (typeof AdminWeb !== 'undefined') {
    Logger.log('AdminWeb keys: %s', JSON.stringify(Object.keys(AdminWeb)));
    ['doGetAdmin', 'assertAdminAccess', 'getClientInit'].forEach(fn => {
      if (typeof AdminWeb[fn] === 'function') {
        Logger.log('=== AdminWeb.%s ===\n%s', fn, AdminWeb[fn].toString());
      }
    });
  }

  candidates.forEach(name => {
    try {
      const src = ScriptApp.getProjectTriggers ? '' : '';
      const file = SpreadsheetApp.getActiveSpreadsheet();
      void src; void file;
    } catch (e) {}
  });

  // doGet 周辺で AdminWeb や CAPS_ADMIN_WEB_KEY_V1 を参照している関数をダンプ
  ['api_login', 'api_getPublicBootstrap'].forEach(fnName => {
    try {
      if (typeof globalThis !== 'undefined' && typeof globalThis[fnName] === 'function') {
        Logger.log('%s found', fnName);
      }
    } catch (e) {}
  });
}