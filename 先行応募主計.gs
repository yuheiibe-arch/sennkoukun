// ==========================================
// 実行用関数（上半期：4月〜9月）
// ==========================================
function runFirstHalf() {
  generateDashboard('2026/04/01', '2026/09/30', '2026年度 上半期');
}

// ==========================================
// 実行用関数（下半期：10月〜翌3月）
// ==========================================
function runSecondHalf() {
  generateDashboard('2026/10/01', '2027/03/31', '2026年度 下半期');
}


// ==========================================
// メイン集計エンジン（共通ロジック）
// ==========================================
function generateDashboard(startDateStr, endDateStr, periodLabel) {
  const ssSenkoId = '1F2l_ke19vTyNv-cBcUWZqBtGuV2Nv-YQ7JOeHVQyvEU'; // 先行応募
  const ssStaffId = '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA'; // 常勤・定期非常勤
  const ssYasumiId = '10yPdoOOgqSSGKwoiPAXi83YM9vb_Em8r6Ex-bLfg28M'; // お休み情報
  
  const FY_START = new Date(startDateStr);
  const FY_END = new Date(endDateStr);
  FY_START.setHours(0,0,0,0);
  FY_END.setHours(0,0,0,0);
  
  const allDates = [];
  let d = new Date(FY_START);
  while (d <= FY_END) {
    const y = d.getFullYear();
    const m = ("0" + (d.getMonth() + 1)).slice(-2);
    const day = ("0" + d.getDate()).slice(-2);
    allDates.push({ key: `${y}-${m}-${day}`, dateObj: new Date(d) });
    d.setDate(d.getDate() + 1);
  }

  // ★2026年度（4月〜翌3月）の祝日を網羅
  const holidayList = [
    '2026-04-29', '2026-05-03', '2026-05-04', '2026-05-05', '2026-05-06',
    '2026-07-20', '2026-08-11', '2026-09-21', '2026-09-22', '2026-09-23',
    '2026-10-12', '2026-11-03', '2026-11-23', 
    '2027-01-01', '2027-01-11', '2027-02-11', 
    '2027-02-23', '2027-03-21', '2027-03-22'
  ];

  function isNewYear(dateObj) {
    const month = dateObj.getMonth() + 1;
    const date = dateObj.getDate();
    return (month === 12 && date >= 29) || (month === 1 && date <= 3);
  }

  function isHoliday(dateObj) {
    const y = dateObj.getFullYear();
    const m = ("0" + (dateObj.getMonth() + 1)).slice(-2);
    const day = ("0" + dateObj.getDate()).slice(-2);
    return holidayList.includes(`${y}-${m}-${day}`);
  }

  const kansaiKeywords = ["東岸和田", "阿波座", "天美", "堺鉄砲町", "長吉長原", "鶴見緑地", "豊中", "今里", "千里丘", "あべの"];
  
  // ★ いただいた新規開院日を追加！
  const openDates = {
    "千里丘": new Date("2026/04/01"),
    "相模大野": new Date("2026/04/01"),
    "つくば": new Date("2026/07/01"),
    "妙典": new Date("2026/08/01"),
    "あべのキューズ": new Date("2026/08/01"),
    "宮前平": new Date("2026/12/01"),
    "幕張ベイパーク": new Date("2026/12/01"),
    "新浦安": new Date("2027/02/01"),
    "国分寺": new Date("2027/03/01"),
    "吉川美南": new Date("2027/03/01")
  };
  
  const locationStats = {};
  const dashboard = {
    kantoReq: 0, kansaiReq: 0,
    kantoJokin: 0, kansaiJokin: 0,
    kantoHijokin: 0, kansaiHijokin: 0,
    kantoSenko: 0, kansaiSenko: 0
  };

  function calculateRequiredHours(locKey) {
    let start = FY_START;
    if (openDates[locKey] && openDates[locKey] > FY_START) start = openDates[locKey];
    if (start > FY_END) return 0;
    
    let days = 0;
    let tempDate = new Date(start);
    while (tempDate <= FY_END) { days++; tempDate.setDate(tempDate.getDate() + 1); }
    return days * 10; 
  }

  function extractTime(line) {
    const m = line.match(/(\d{1,2}(?::\d{2})?)\s*[-〜~～ー－]\s*(\d{1,2}(?::\d{2})?)/);
    if (m) {
      return { raw: m[0], start: m[1].includes(':') ? m[1] : m[1] + ':00', end: m[2].includes(':') ? m[2] : m[2] + ':00' };
    }
    return null;
  }

  const masterLocations = [
    "西葛西", "北葛西", "代官山", "亀有", "柏の葉", "錦糸町", "武蔵小杉", "東品川", 
    "志木", "越谷レイクタウン", "武蔵小山", "光が丘", "板橋", "川口", "流山おおたかの森", 
    "八千代緑が丘", "南浦和", "西新井", "天王町", "草加松原", "東雲", "海老名", "茅ヶ崎", 
    "千葉ニュータウン中央", "小田栄", "川越", "新鎌ケ谷", "国立", "稲毛海岸", "所沢", 
    "東戸塚", "東岸和田", "相模原", "高田", "阿波座", "村上", "天美", "新百合ヶ丘", 
    "堺鉄砲町", "長吉長原", "北綾瀬", "与野", "鶴見緑地", "豊中", "武蔵境", "用賀", 
    "今里", "二和向台", "千里丘", "相模大野", "つくば", "妙典", "あべのキューズ", 
    "宮前平", "幕張ベイパーク", "新浦安", "国分寺", "吉川美南",
    "流山", "八千代", "千葉NT", "千葉ニュータウン", "長原", "あべの", "越谷", "新鎌", "18"
  ];

  function getLocationKey(rawLocation, specialty = "") {
    let loc = rawLocation.replace(/【|】/g, "").replace(/[（\(].*?[）\)]/g, "").trim();
    if (loc.includes("MQC")) return "MQC";

    let bestMatch = ""; let lastIdx = -1;
    for (let k of masterLocations) {
      if (k === "18" && !/\b18\b/.test(loc) && loc !== "18") continue;
      let idx = loc.lastIndexOf(k);
      if (idx > lastIdx) { lastIdx = idx; bestMatch = k; } 
      else if (idx !== -1 && idx === lastIdx) { if (k.length > bestMatch.length) bestMatch = k; }
    }
    if (bestMatch) loc = bestMatch;

    if (loc.includes("流山")) loc = "流山おおたかの森";
    if (loc.includes("八千代")) loc = "八千代緑が丘";
    if (loc.includes("千葉NT") || loc.includes("千葉ニュータウン")) loc = "千葉ニュータウン中央";
    if (loc.includes("長原") && !loc.includes("長吉")) loc = "長吉長原";
    if (loc === "あべの") loc = "あべのキューズ";
    if (loc === "越谷") loc = "越谷レイクタウン";
    if (loc.includes("新鎌")) loc = "新鎌ケ谷";
    if (loc === "18" || loc === "18.") loc = "西新井";

    if (loc.includes("亀有")) return (rawLocation.includes("内科") || specialty.includes("内科")) ? "亀有（内科）" : "亀有（小児科）";
    if (loc.includes("北葛西")) return (rawLocation.includes("内科") || specialty.includes("内科")) ? "北葛西（内科）" : "北葛西（小児科）";

    return loc;
  }

  function initLoc(locKey) {
    if (!locationStats[locKey]) {
      const region = kansaiKeywords.some(k => locKey.includes(k)) ? "関西" : "関東";
      const reqHours = calculateRequiredHours(locKey);
      locationStats[locKey] = {
        region: region, calendar: {}, 
        jokinTotal: 0, hijokinTotal: 0, senkoTotal: 0, yasumiTotal: 0,
        senkoDoctors: new Set(), jokinDoctors: new Set(), hijokinDoctors: new Set(),
        required: reqHours
      };
      allDates.forEach(dt => { locationStats[locKey].calendar[dt.key] = {}; });
      if (region === "関東") dashboard.kantoReq += reqHours;
      if (region === "関西") dashboard.kansaiReq += reqHours;
    }
  }

  function getSlots(startTime, endTime) {
    let startH = parseInt(startTime.split(':')[0], 10) || 0;
    let startM = parseInt(startTime.split(':')[1], 10) || 0;
    let endH = parseInt(endTime.split(':')[0], 10) || 0;
    let endM = parseInt(endTime.split(':')[1], 10) || 0;
    
    let startIdx = startH * 2 + (startM >= 30 ? 1 : 0);
    let endIdx = endH * 2 + (endM >= 30 ? 1 : 0);
    
    let slots = [];
    for (let i = startIdx; i < endIdx; i++) {
      if (i < 18 || i >= 42) continue;
      if (i >= 26 && i < 30) continue; 
      slots.push(i);
    }
    return slots; 
  }

  const weekDayMap = { '日':0, '月':1, '火':2, '水':3, '木':4, '金':5, '土':6 };
  function doesPatternMatch(dateObj, pattern) {
    let p = pattern.replace(/月[〜～\-~]金/g, "月火水木金").replace(/月[〜～\-~]木/g, "月火水木")
                   .replace(/火[〜～\-~]金/g, "火水木金").replace(/火[〜～\-~]土/g, "火水木金土").replace(/月[〜～\-~]土/g, "月火水木金土");

    const daysInPattern = p.match(/[日月火水木金土]/g);
    if (!daysInPattern) return false;

    const todayChar = Object.keys(weekDayMap).find(key => weekDayMap[key] === dateObj.getDay());
    if (!daysInPattern.includes(todayChar)) return false;

    if (p.includes("第")) {
      const nthMatches = p.match(/\d/g);
      if (nthMatches) {
        const nth = Math.floor((dateObj.getDate() - 1) / 7) + 1;
        if (!nthMatches.includes(nth.toString())) return false;
      }
    }
    return true; 
  }

  // ==========================================
  // 3. 先行応募データの処理（純粋な時間を算出・重複排除しない）
  // ==========================================
  try {
    const sheetSenko = SpreadsheetApp.openById(ssSenkoId).getSheetByName('先行応募確認');
    if (sheetSenko) {
      const data = sheetSenko.getDataRange().getDisplayValues();
      const areas = data[0]; const locations = data[1]; const names = data[3]; 
      
      for (let i = 4; i < data.length; i++) {
        const row = data[i]; const dateVal = row[0].trim();
        if (!dateVal) continue;
        
        let dateObj = new Date(dateVal.replace(/年|月/g, '/').replace(/日/g, ''));
        dateObj.setHours(0,0,0,0);
        if (isNaN(dateObj) || dateObj < FY_START || dateObj > FY_END) continue;
        
        for (let c = 3; c < row.length; c++) {
          const cellVal = row[c].trim();
          if (!cellVal || areas[c].includes("MQC") || locations[c].includes("MQC") || cellVal.includes("MQC")) continue;
          
          const doctorName = names[c] ? names[c].trim() : "";
          const lines = cellVal.split(/\r?\n/);
          for (let j = 0; j < lines.length; j++) {
            const line = lines[j].trim();
            if (!line || line.includes("MQC")) continue;
            
            const timeExt = extractTime(line);
            if (timeExt) {
              let locName = "";
              let prefix = line.replace(timeExt.raw, "").replace(/[（\(].*?[）\)]/g, "").trim();
              prefix = prefix.replace(/[：:]$/, "").replace(/【|】/g, "").trim();
              if (prefix) locName = prefix; else locName = locations[c].trim();
              if (!locName) locName = "拠点不明";
              
              const locKey = getLocationKey(locName);
              if (locKey === "MQC") continue;
              initLoc(locKey);
              
              const slots = getSlots(timeExt.start, timeExt.end);
              if (slots.length > 0) {
                const hours = slots.length * 0.5;
                locationStats[locKey].senkoTotal += hours; // 純粋な獲得時間としてそのまま加算
                if (doctorName) locationStats[locKey].senkoDoctors.add(doctorName);
                if (locationStats[locKey].region === "関東") dashboard.kantoSenko += hours;
                if (locationStats[locKey].region === "関西") dashboard.kansaiSenko += hours;
              }
            }
          }
        }
      }
    }
  } catch(e) {}

  // ==========================================
  // 4. 常勤・非常勤データの処理
  // ==========================================
  try {
    const ssStaff = SpreadsheetApp.openById(ssStaffId);
    ['常勤2026年度', '定期非常勤2026年度'].forEach(sheetName => {
      const sheet = ssStaff.getSheetByName(sheetName);
      if (!sheet) return;
      const isJokin = sheetName === '常勤2026年度';
      const data = sheet.getDataRange().getDisplayValues();
      if(data.length < 2) return;
      
      const headers = data[0];
      let colName = headers.findIndex(h => h && (h.includes('氏名') || h.includes('名前') || h.includes('医師')));
      if (colName === -1) colName = 1; 
      
      let colHireDate = headers.findIndex(h => h && h.includes('入職日'));
      let colRetireDate = headers.findIndex(h => h && h.includes('退職日'));
      const colSpecialty = headers.indexOf('専門');
      const colHoliday = headers.indexOf('祝日');
      const colNewYear = headers.indexOf('年末年始');
      
      let colRemarks = headers.findIndex(h => h && h.includes('勤務備考'));
      if (colRemarks === -1 && data[1]) colRemarks = data[1].findIndex(h => h && h.includes('勤務備考'));
      if (colRemarks === -1) return;
      
      for (let i = 1; i < data.length; i++) {
        const doctorName = data[i][colName] ? data[i][colName].trim() : "不明";
        const remarks = data[i][colRemarks];
        if (!remarks) continue; 
        
        let hireDate = colHireDate !== -1 ? new Date(data[i][colHireDate]) : FY_START;
        let retireDate = colRetireDate !== -1 && data[i][colRetireDate] ? new Date(data[i][colRetireDate]) : new Date('2099/12/31');
        if (isNaN(hireDate)) hireDate = FY_START; 
        
        const validStart = hireDate > FY_START ? hireDate : FY_START;
        const validEnd = retireDate < FY_END ? retireDate : FY_END;
        if (validStart > validEnd) continue;
        
        const specialty = data[i][colSpecialty] || "";
        const holidayVal = colHoliday !== -1 ? data[i][colHoliday] : "";
        const newYearVal = colNewYear !== -1 ? data[i][colNewYear] : "";
        let baseNoHoliday = holidayVal.includes("無") || holidayVal.includes("なし");
        let baseNoNewYear = newYearVal.includes("無") || newYearVal.includes("なし");

        const blocks = [];
        let currentBlock = { lines: [], isNoHoliday: baseNoHoliday, isNoNewYear: baseNoNewYear, start: validStart, end: validEnd };
        
        const rawLines = remarks.split('\n').map(l => l.trim()).filter(l => l && !l.includes("MQC") && !l.includes("シフトなし"));
        
        rawLines.forEach(line => {
          const periodMatch = line.match(/(\d{4}\/\d{1,2}\/\d{1,2})\s*[-〜~～ー－]\s*((\d{4}\/\d{1,2}\/\d{1,2})?)/);
          if (periodMatch) {
            currentBlock = { lines: [], isNoHoliday: baseNoHoliday, isNoNewYear: baseNoNewYear, start: validStart, end: validEnd };
            blocks.push(currentBlock);
            const bs = new Date(periodMatch[1]); currentBlock.start = bs > validStart ? bs : validStart;
            if (periodMatch[2]) { const be = new Date(periodMatch[2]); currentBlock.end = be < validEnd ? be : validEnd; }
          } else {
            if (blocks.length === 0) blocks.push(currentBlock);
            if (line.match(/祝日/)) {
              if (line.includes("勤務なし")) currentBlock.isNoHoliday = true;
              if (line.includes("勤務あり")) currentBlock.isNoHoliday = false;
            }
            if (line.match(/年末年始/)) {
              if (line.includes("勤務なし")) currentBlock.isNoNewYear = true;
              if (line.includes("勤務あり")) currentBlock.isNoNewYear = false;
            }
            if (line.includes("【")) currentBlock.lines.push(line);
          }
        });

        blocks.forEach(block => {
          if (block.start > block.end) return;
          
          block.lines.forEach(line => {
            const timeExt = extractTime(line);
            if (timeExt) {
              const locMatch = line.match(/【([^】]+)】/);
              if (!locMatch) return;
              
              const rawLoc = locMatch[1];
              if (rawLoc.includes("MQC")) return;
              const locKey = getLocationKey(rawLoc, specialty);
              initLoc(locKey);
              
              let pattern = line.replace(locMatch[0], "").replace(timeExt.raw, "").replace(/[：:]$/, "").trim();
              const slots = getSlots(timeExt.start, timeExt.end);
              if (slots.length === 0) return;
              
              allDates.forEach(dt => {
                if (dt.dateObj >= block.start && dt.dateObj <= block.end) {
                  if (doesPatternMatch(dt.dateObj, pattern)) {
                    if (isNewYear(dt.dateObj) && block.isNoNewYear) return;
                    if (isHoliday(dt.dateObj) && block.isNoHoliday) return;

                    slots.forEach(s => {
                      if (!locationStats[locKey].calendar[dt.key][s]) locationStats[locKey].calendar[dt.key][s] = { jokin: 0, hijokin: 0, yasumi: 0 };
                      if (isJokin) {
                        locationStats[locKey].calendar[dt.key][s].jokin++;
                      } else {
                        locationStats[locKey].calendar[dt.key][s].hijokin++;
                      }
                    });
                    
                    if (isJokin && doctorName !== "不明") locationStats[locKey].jokinDoctors.add(doctorName);
                    if (!isJokin && doctorName !== "不明") locationStats[locKey].hijokinDoctors.add(doctorName);
                  }
                }
              });
            }
          });
        });
      }
    });
  } catch(e) {
    Logger.log("常勤・非常勤処理エラー: " + e.toString());
  }

  // ==========================================
  // 5. お休みデータの処理
  // ==========================================
  try {
    const ssYasumi = SpreadsheetApp.openById(ssYasumiId);
    const sheetYasumi = ssYasumi.getSheetByName('お休み情報');
    if (sheetYasumi) {
      const data = sheetYasumi.getDataRange().getDisplayValues();
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const dateStr = row[0].trim(); const startTime = row[2].trim(); const endTime = row[3].trim(); const rawLoc = row[4].trim(); 
        if (!dateStr || !startTime || !endTime || !rawLoc) continue;
        
        let dateObj = new Date(dateStr.replace(/年|月/g, '/').replace(/日/g, ''));
        dateObj.setHours(0,0,0,0);
        if (isNaN(dateObj) || dateObj < FY_START || dateObj > FY_END) continue;
        
        const y = dateObj.getFullYear(); const m = ("0" + (dateObj.getMonth() + 1)).slice(-2); const day = ("0" + dateObj.getDate()).slice(-2);
        const dKey = `${y}-${m}-${day}`;
        
        const locKey = getLocationKey(rawLoc);
        if (locKey === "MQC") continue;
        initLoc(locKey);
        
        const slots = getSlots(startTime, endTime);
        if (slots.length > 0 && locationStats[locKey].calendar[dKey]) {
          slots.forEach(s => {
            if (!locationStats[locKey].calendar[dKey][s]) locationStats[locKey].calendar[dKey][s] = { jokin: 0, hijokin: 0, yasumi: 0 };
            locationStats[locKey].calendar[dKey][s].yasumi++;
          });
        }
      }
    }
  } catch(e) {}

  // ==========================================
  // 6. 統計の集約処理（重複排除エンジン）
  // ==========================================
  dashboard.kantoJokin = 0; dashboard.kansaiJokin = 0;
  dashboard.kantoHijokin = 0; dashboard.kansaiHijokin = 0;

  for (let loc in locationStats) {
    let stats = locationStats[loc];
    let pureJokin = 0, pureHijokin = 0, pureYasumi = 0;
    let trueSecuredHours = 0;

    let openDate = FY_START;
    if (openDates[loc] && openDates[loc] > FY_START) openDate = openDates[loc];

    Object.keys(stats.calendar).forEach(dateKey => {
      let d = new Date(dateKey.replace(/-/g, '/')); d.setHours(0,0,0,0);
      if (d >= openDate && d <= FY_END) {
        Object.values(stats.calendar[dateKey]).forEach(slot => {
          let j = slot.jokin || 0;
          let h = slot.hijokin || 0;
          let y = slot.yasumi || 0;
          
          pureYasumi += y * 0.5;

          // お休みがあれば、常勤 → 非常勤 の順で優先的に相殺
          while(y > 0 && j > 0) { j--; y--; }
          while(y > 0 && h > 0) { h--; y--; }

          // それでも人が残っていれば「確保済」
          if (j + h > 0) {
            trueSecuredHours += 0.5;
            // カウントの優先順位：常勤 > 非常勤（重複時は1人分としてカウント）
            if (j > 0) {
              pureJokin += 0.5;
            } else if (h > 0) {
              pureHijokin += 0.5;
            }
          }
        });
      }
    });

    stats.pureJokin = pureJokin;
    stats.pureHijokin = pureHijokin;
    stats.pureYasumi = pureYasumi;
    stats.trueSecuredHours = trueSecuredHours;
    stats.recruitHours = stats.required - trueSecuredHours;
    stats.ratioVal = stats.required > 0 ? (trueSecuredHours / stats.required) * 100 : 0;
    
    // ★ 各拠点の常勤比率： 常勤（完全重複排除済） ÷ 全営業時間
    stats.jokinRatioVal = stats.required > 0 ? (pureJokin / stats.required) * 100 : 0;

    if (stats.region === "関東") {
      dashboard.kantoJokin += pureJokin;
      dashboard.kantoHijokin += pureHijokin;
    } else {
      dashboard.kansaiJokin += pureJokin;
      dashboard.kansaiHijokin += pureHijokin;
    }
  }

  // ==========================================
  // 7. 結果の出力
  // ==========================================
  const ratioKanto = dashboard.kantoReq > 0 ? ((dashboard.kantoJokin / dashboard.kantoReq) * 100).toFixed(1) : "0.0";
  const ratioKansai = dashboard.kansaiReq > 0 ? ((dashboard.kansaiJokin / dashboard.kansaiReq) * 100).toFixed(1) : "0.0";

  Logger.log('==================================================');
  Logger.log(`■ ダッシュボード (${periodLabel} ${startDateStr} 〜 ${endDateStr})`);
  Logger.log('==================================================');
  Logger.log(`全医師必要時間（全営業時間）：`);
  Logger.log(`  関東: ${dashboard.kantoReq} 時間`);
  Logger.log(`  関西: ${dashboard.kansaiReq} 時間`);
  Logger.log(`\n常勤時間（重複排除・お休み相殺済）：`);
  Logger.log(`  関東: ${dashboard.kantoJokin} 時間`);
  Logger.log(`  関西: ${dashboard.kansaiJokin} 時間`);
  Logger.log(`\n定期非常勤時間（重複排除・お休み相殺済）：`);
  Logger.log(`  関東: ${dashboard.kantoHijokin} 時間`);
  Logger.log(`  関西: ${dashboard.kansaiHijokin} 時間`);
  Logger.log(`\n常勤比率関東： ${ratioKanto} %`);
  Logger.log(`常勤比率関西： ${ratioKansai} %`);
  Logger.log(`\n先行応募時間（純粋な獲得時間・重複排除なし）：`);
  Logger.log(`  関東: ${dashboard.kantoSenko} 時間`);
  Logger.log(`  関西: ${dashboard.kansaiSenko} 時間`);
  Logger.log('==================================================\n');

  function printRegionDataSorted(regionTarget) {
    const targets = Object.keys(locationStats).filter(loc => locationStats[loc].region === regionTarget);
    const results = targets.map(loc => {
      const stats = locationStats[loc];
      return {
        loc: loc, stats: stats,
        senko: stats.senkoDoctors.size > 0 ? Array.from(stats.senkoDoctors).join(', ') : "なし",
        jokin: stats.jokinDoctors.size > 0 ? Array.from(stats.jokinDoctors).join(', ') : "なし",
        hijokin: stats.hijokinDoctors.size > 0 ? Array.from(stats.hijokinDoctors).join(', ') : "なし"
      };
    });
    
    // 充足率の降順（高い順）でソート
    results.sort((a, b) => b.stats.ratioVal - a.stats.ratioVal || b.stats.trueSecuredHours - a.stats.trueSecuredHours);
    
    results.forEach(res => {
      Logger.log(`拠点: ${res.loc.padEnd(12, ' ')}`);
      Logger.log(`  - 全営業時間: ${res.stats.required} 時間`);
      Logger.log(`  - 確保済時間: ${res.stats.trueSecuredHours} 時間`);
      Logger.log(`  - 全募集時間: ${res.stats.recruitHours > 0 ? res.stats.recruitHours : 0} 時間`);
      Logger.log(`  - 充足率:     ${res.stats.ratioVal.toFixed(1)} %`);
      Logger.log(`  - 常勤比率:   ${res.stats.jokinRatioVal.toFixed(1)} %`);
      Logger.log(`    (確保内訳 -> 常勤:${res.stats.pureJokin}h / 非常勤:${res.stats.pureHijokin}h / 休み反映枠:${res.stats.pureYasumi}h)`);
      Logger.log(`  - 常勤医師:   ${res.jokin}`);
      Logger.log(`  - 非常勤医師: ${res.hijokin}`);
      Logger.log(`  - 先行応募:   ${res.stats.senkoTotal} 時間 (${res.senko})`);
      Logger.log('--------------------------------------------------');
    });
  }

  Logger.log('\n==================================================');
  Logger.log('■ 関東エリア 拠点別集計（充足率降順）');
  Logger.log('==================================================');
  printRegionDataSorted("関東");

  Logger.log('\n==================================================');
  Logger.log('■ 関西エリア 拠点別集計（充足率降順）');
  Logger.log('==================================================');
  printRegionDataSorted("関西");
}