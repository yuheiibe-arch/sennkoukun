function debug_onlyMigration543821() {
  const ss = SpreadsheetApp.openById('13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k');
  ss.getSheets().forEach(sh => {
    const hits = sh.createTextFinder('543821').findAll();
    if (hits.length === 0) return;
    const h = sh.getRange(1, 1, 2, sh.getLastColumn()).getDisplayValues();
    hits.forEach(c => {
      const r = c.getRow();
      const vals = sh.getRange(r, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
      const out = vals.map((v, i) => v ? `[${i+1}:${h[0][i]||''}/${h[1][i]||''}]=${v.replace(/\r?\n/g,' ⏎ ')}` : '').filter(Boolean);
      console.log(`シート:${sh.getName()}(gid=${sh.getSheetId()}) 行:${r}\n` + out.join('\n'));
    });
  });
}