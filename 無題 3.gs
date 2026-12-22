/**
 * ズレが出ている6拠点（東岸和田・天美・鶴見緑地・阿波座・今里・長吉長原）について、
 * 移行シートの元テキストや他シートに医師配置・隔週/第N週の記載がないかを確認する
 */
function debug_inspectSixKansaiBasesRaw() {
  const MIGRATION_SS_ID = '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k';
  const targetBases = ['東岸和田', '天美', '鶴見緑地', '阿波座', '今里', '長吉長原'];

  function matchesTarget(text) {
    const t = String(text || '');
    return targetBases.some(b => t.includes(b));
  }

  const migSs = SpreadsheetApp.openById(MIGRATION_SS_ID);
  Logger.log('=== [移行SS シート一覧] ===');
  Logger.log('%s', JSON.stringify(migSs.getSheets().map(s => s.getName())));

  ['(調整)常勤2027年度', '(調整)定期非常勤2027年度'].forEach(shName => {
    const sh = migSs.getSheetByName(shName);
    if (!sh) return;
    const vals = sh.getDataRange().getDisplayValues();
    Logger.log('=== [%s] 対象6拠点の該当行（全列表示） ===', shName);
    for (let r = 1; r < vals.length; r++) {
      const joined = vals[r].join(' ');
      if (matchesTarget(joined)) {
        const nonEmptyCols = [];
        vals[r].forEach((c, idx) => {
          const s = String(c || '').trim();
          if (s) nonEmptyCols.push(`${vals[0][idx] || 'C' + (idx + 1)}:${s}`);
        });
        Logger.log('  R%s -> %s', r + 1, nonEmptyCols.join(' | '));
      }
    }
  });
}