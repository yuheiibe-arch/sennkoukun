function transferShiftDataToExternalSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName("先行応募確認");
  
  // 書き換え先のスプレッドシートIDを指定して開く
  const targetSpreadsheetId = "10yPdoOOgqSSGKwoiPAXi83YM9vb_Em8r6Ex-bLfg28M";
  const targetSs = SpreadsheetApp.openById(targetSpreadsheetId);
  const targetSheet = targetSs.getSheetByName("先行応募");
  
  if (!sourceSheet || !targetSheet) return;

  // ===== 1. 転記先の2行目以降をクリア（値とプルダウン設定の両方） =====
  const targetMaxRow = targetSheet.getMaxRows();
  if (targetMaxRow >= 2) {
    // A列（日付）をクリア
    targetSheet.getRange(2, 1, targetMaxRow - 1, 1).clearContent();
    // C〜G列をクリア（値も入力規則も）※B列（曜日）の数式は維持
    targetSheet.getRange(2, 3, targetMaxRow - 1, 5).clear({contentsOnly: true, validationsOnly: true});
  }

  // ===== 2. データ読み取りと変換 =====
  const sourceValues = sourceSheet.getDataRange().getDisplayValues();
  const defaultLocations = sourceValues[1]; // 2行目
  const medIds = sourceValues[2];           // 3行目
  const names = sourceValues[3];            // 4行目
  
  const targetDateData = [];
  const targetOtherData = [];
  
  // 重複判定用のSetを作成
  const seenKeys = new Set();

  for (let r = 4; r < sourceValues.length; r++) {
    const row = sourceValues[r];
    const date = row[0];
    if (!date) continue;

    for (let c = 3; c < row.length; c++) {
      let cellValue = row[c].trim();
      if (!cellValue || cellValue === "休") continue;
      
      const lines = cellValue.split(/\r?\n/);
      lines.forEach(line => {
        line = line.trim();
        if (!line || line === "休") return;
        
        const match = line.match(/^(.*?)(?:[:：\s])?(\d{1,2}(?:[:：]\d{2})?)\s*[-ー～]\s*(\d{1,2}(?:[:：]\d{2})?)$/);
        
        if (match) {
          const locMatch = match[1].trim();
          const locationStr = locMatch ? locMatch : (defaultLocations[c] ? defaultLocations[c].trim() : "拠点不明");
          const startHour = formatTime(match[2]);
          const endHour = formatTime(match[3]);
          
          // 重複チェック用の一意のキーを作成 (日付_開始_終了_拠点_名前_ID)
          const uniqueKey = `${date}_${startHour}_${endHour}_${locationStr}_${names[c]}_${medIds[c]}`;
          
          // まだ処理されていない（Setにキーが存在しない）場合のみ追加する
          if (!seenKeys.has(uniqueKey)) {
            seenKeys.add(uniqueKey); // キーを記録
            
            targetDateData.push([date]);
            targetOtherData.push([
              startHour,   // C列
              endHour,     // D列
              locationStr, // E列
              names[c],    // F列
              medIds[c]    // G列
            ]);
          }
        }
      });
    }
  }

  // ===== 3. 書き込み処理 =====
  if (targetDateData.length > 0) {
    // 値を書き込む
    targetSheet.getRange(2, 1, targetDateData.length, 1).setValues(targetDateData);
    targetSheet.getRange(2, 3, targetOtherData.length, 5).setValues(targetOtherData);
    
    // ===== 4. 入力規則の再設定（警告モード） =====
    const templateValidations = targetSheet.getRange(2, 3, 1, 3).getDataValidations()[0];
    
    if (templateValidations && templateValidations.some(v => v !== null)) {
      const newRulesPerRow = templateValidations.map(rule => {
        if (rule) {
          return rule.copy().setAllowInvalid(true).build();
        }
        return null;
      });
      
      const allNewRules = [];
      for (let i = 0; i < targetOtherData.length; i++) {
        allNewRules.push(newRulesPerRow);
      }
      targetSheet.getRange(2, 3, targetOtherData.length, 3).setDataValidations(allNewRules);
    }
  }
}

function formatTime(t) {
  let timeStr = t.replace(/[：]/g, ':');
  if (!timeStr.includes(':')) { timeStr += ':00'; }
  let parts = timeStr.split(':');
  let h = ("0" + parts[0]).slice(-2);
  let m = ("0" + parts[1]).slice(-2);
  return h + ":" + m;
}