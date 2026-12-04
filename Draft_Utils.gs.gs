// ==================================================
// 【Draft_Utils】共通補助関数 & マスタデータ取得
// ==================================================

// 文案シートの該当行を非表示にする
function hideDraftRow(doctorName) {
  if (!doctorName) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const draftSheet = ss.getSheetByName(CONFIG.DRAFT_SHEET_NAME);
  if (!draftSheet) return;
  const lastRow = draftSheet.getLastRow();
  if (lastRow < 2) return;
  const names = draftSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const index = names.indexOf(doctorName);
  if (index !== -1) {
    draftSheet.hideRows(index + 2);
  }
}

// ヘッダー名から列番号のマッピングを作成
function getHeaderMap(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return null;
  const headers = sheet.getRange(1, 1, lastCol).getValues()[0];
  let map = {};
  headers.forEach((h, i) => {
    if (h) map[h.toString().trim()] = i + 1;
  });
  return map;
}

// 文案シート取得または作成
function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) { sheet = ss.insertSheet(name); sheet.appendRow(["氏名", "文案"]); }
  return sheet;
}

// 既作成者リスト取得
function getExistingDraftNames(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
}

// ==================================================
// 【重要】 解析・生成・正規化ロジック
// ==================================================

/**
 * 拠点名の正規化（超強力版）
 */
function normalizeLocationName(rawName) {
  if (!rawName) return "";
  
  let name = rawName.toString();

  // 1. 半角→全角変換 (Unicode正規化 NFKC)
  if (name.normalize) {
    name = name.normalize('NFKC');
  }

  return name
    .replace(/[【】\[\]]/g, "") // 隅付き括弧除去
    .replace(/[\(（]?(内科|小児科|皮膚科|整形外科)[\)）]?/g, "") // 科名除去
    .replace(/(病院|クリニック|診療所)$/g, "") // 末尾の施設タイプ除去
    .replace(/\/.*$/, "") // スラッシュ以降除去
    .replace(/\s+/g, "") // 空白完全除去
    .replace(/ヶ/g, "ケ") // 揺れ吸収
    .trim();
}

// シフトテキストを「期間ごと」のグループに分けて解析する
function parseShiftText(text, dept) {
  if (!text) return null;
  const lines = text.toString().split('\n');
  let periods = [];
  let currentPeriod = null;
  let currentShifts = [];
  
  const periodRegex = /^\s*(\d{4}\/\d{1,2}\/\d{1,2}[～~-]\d{4}\/\d{1,2}\/\d{1,2})/;
  const shiftRegex = /【(.*?)】\s*([^：:\s]*)[：:\s]+([0-9]{1,2}:[0-9]{2})[～~-]([0-9]{1,2}:[0-9]{2})/;

  for (let line of lines) {
    line = line.trim();
    if (!line) continue;

    const pMatch = line.match(periodRegex);
    if (pMatch) {
      if (currentShifts.length > 0 || currentPeriod) {
        periods.push({ periodStr: currentPeriod, shifts: currentShifts });
        currentShifts = [];
      }
      currentPeriod = pMatch[1];
      continue;
    }

    const sMatch = line.match(shiftRegex);
    if (sMatch) {
      const cleanLocation = normalizeLocationName(sMatch[1]);
      currentShifts.push({
        location: cleanLocation,
        originalLocation: sMatch[1],
        dayInfo: sMatch[2],
        start: sMatch[3],
        end: sMatch[4],
        uniqueKey: `${cleanLocation}_${sMatch[2]}_${sMatch[3]}-${sMatch[4]}`
      });
    }
  }
  
  if (currentShifts.length > 0 || currentPeriod) {
    periods.push({ periodStr: currentPeriod, shifts: currentShifts });
  }
  
  return periods.length > 0 ? periods : null;
}

// メール本文生成
function generateEmailBody(template, data, rateObj) {
  let body = template;
  
  const hasHoliday = (data.holidayFlag === "有" || data.holidayFlag === "あり" || data.holidayFlag === true);
  const hasYearEnd = (data.yearEndFlag === "有" || data.yearEndFlag === "あり" || data.yearEndFlag === true);

  body = body.replace(/\${doctorName}/g, data.name || "")
             .replace(/\${senderName}/g, data.sender || "")
             .replace(/\${contractPeriod}/g, data.contractPeriod || "") 
             .replace(/\${termName}/g, data.termName || "")             
             .replace(/\${holidayNote}/g, hasHoliday ? "勤務あり" : "勤務なし");

  let yearEndStr = "";
  if (data.termName === "下期") {
    const note = hasYearEnd ? "勤務あり" : "勤務なし";
    yearEndStr = `【年末年始】\n${note}`;
  }
  if (body.includes("${yearEndBlock}")) {
    body = body.replace(/\${yearEndBlock}/g, yearEndStr);
  } else {
    body = body.replace(/\${yearEndNote}/g, hasYearEnd ? "勤務あり" : "勤務なし");
  }

  body = body.replace(/【\${location}（\${department}）】/g, "${location}")
             .replace(/【\${location}】/g, "${location}")
             .replace(/（\${department}）/g, "")
             .replace(/\(\${department}\)/g, "")
             .replace(/毎週\${dayOfWeek}/g, "")
             .replace(/\${dayOfWeek}/g, "");

  let finalLocationBlock = "";
  const mapData = fetchMasterData(); 
  const map = mapData.map;
  
  const periods = data.shiftInfo;
  if (!periods) return body.replace(/\${location}/g, "");

  if (data.isJokin) {
    let periodBlocks = [];
    for (let i = 0; i < periods.length; i++) {
      let p = periods[i];
      let currentStr = "";
      if (p.periodStr) currentStr += `【${p.periodStr}】\n`;
      
      let sBlocks = [];
      p.shifts.forEach(shift => {
        const rawKey = normalizeLocationName(shift.location);
        const finalLoc = map[rawKey] || shift.location;
        sBlocks.push(`【${finalLoc}】 ${shift.dayInfo || ""}\n${shift.start}-${shift.end}`);
      });
      currentStr += sBlocks.join("\n\n");
      periodBlocks.push(currentStr);
    }
    finalLocationBlock = periodBlocks.join("\n\n--------------------------------------------------\n");

  } else {
    let periodBlocks = [];

    for (let i = 0; i < periods.length; i++) {
      let p = periods[i];
      let currentStr = "";
      
      if (p.periodStr) {
        currentStr += `【${p.periodStr}】\n`;
      }

      if (i === 0) {
        currentStr += buildShiftsBlock(p.shifts, data.dept, rateObj, map, hasHoliday, data.isSpecialRate);
      } else {
        const prevKeys = periods[i-1].shifts.map(s => s.uniqueKey);
        const currKeys = p.shifts.map(s => s.uniqueKey);
        
        const addedShifts = p.shifts.filter(s => !prevKeys.includes(s.uniqueKey));
        const removedShifts = periods[i-1].shifts.filter(s => !currKeys.includes(s.uniqueKey));

        let changes = [];
        
        if (removedShifts.length > 0) {
          let removedStr = "※上記のご勤務から、以下の勤務が【終了】となります。\n";
          removedShifts.forEach(rs => {
            const rawKey = normalizeLocationName(rs.location);
            const finalLoc = map[rawKey] || rs.location;
            removedStr += `・【${finalLoc}】 ${rs.dayInfo || ""} ${rs.start}-${rs.end}\n`;
          });
          changes.push(removedStr.trim());
        }

        if (addedShifts.length > 0) {
          let addedStr = "※上記のご勤務に加えて、以下の勤務が【追加】となります。\n";
          addedStr += buildShiftsBlock(addedShifts, data.dept, rateObj, map, hasHoliday, data.isSpecialRate);
          changes.push(addedStr);
        }

        if (changes.length > 0) {
          currentStr += changes.join("\n\n");
        } else {
          currentStr += "※変更なし";
        }
      }
      
      periodBlocks.push(currentStr);
    }
    finalLocationBlock = periodBlocks.join("\n\n--------------------------------------------------\n\n");
  }
  
  body = body.replace(/\${location}/g, finalLocationBlock)
             .replace(/\${department}/g, data.dept || "")
             .replace(/毎週曜日/g, "")
             .replace(/^[\s　]*曜日[\s　]*$/gm, "")
             .replace(/日給：\${dailyPay}円/g, "")
             .replace(/\${dailyPay}/g, "")
             .replace(/\${salaryDetails}/g, "")
             .replace(/\${startTime}.*?\${endTime}/g, "")
             .replace(/\${startTime}/g, "")
             .replace(/\${endTime}/g, "");
             
  body = body.replace(/\n[\s　]*\n[\s　]*\n+/g, "\n\n"); 
  return body;
}

// 指定されたシフト配列から平日・土日ブロックを組み立てるヘルパー関数
function buildShiftsBlock(shifts, dept, rateObj, map, hasHoliday, isSpecialRate) {
  let weekdayShifts = [];
  let weekendShifts = [];
  
  shifts.forEach(shift => {
    if (shift.dayInfo && shift.dayInfo.match(/[月火水木金]/)) {
      weekdayShifts.push(shift);
    } else {
      weekendShifts.push(shift);
    }
  });

  let blocks = [];
  
  if (weekdayShifts.length > 0) {
    let weekdayBlock = "";
    if (hasHoliday) weekdayBlock += "平日\n"; 

    weekdayShifts.forEach((shift, index) => {
      if (index > 0) weekdayBlock += "\n\n";
      weekdayBlock += calculatePayBlock(shift, dept, rateObj, map, false, false, isSpecialRate);
    });
    blocks.push(weekdayBlock);

    if (hasHoliday) {
      let holidayBlock = "祝日については、祝日給与が適用になります。\n";
      weekdayShifts.forEach((shift, index) => {
        if (index > 0) holidayBlock += "\n";
        holidayBlock += calculatePayBlock(shift, dept, rateObj, map, true, false, isSpecialRate);
      });
      blocks.push(holidayBlock);
    }
  }

  if (weekendShifts.length > 0) {
    let weekendBlock = "";
    weekendShifts.forEach((shift, index) => {
      if (index > 0) weekendBlock += "\n\n";
      weekendBlock += calculatePayBlock(shift, dept, rateObj, map, false, true, isSpecialRate); 
    });
    blocks.push(weekendBlock);
  }
  
  return blocks.join("\n\n");
}

function calculatePayBlock(shift, dept, rateObj, map, isHolidayMode, isWeekendOnly, isSpecialRate) {
  const isPediatrics = (dept && dept.includes("小児"));
  const baseHourly = isPediatrics ? 10000 : 9000;
  
  let shiftPay = 0;
  let details = [];
  
  let rateInfo = null;
  // ★特別時給の場合は、まず古い表(2025)を探し、無ければ新しい表(2026)を探す（新拠点対応）
  if (isSpecialRate) {
    rateInfo = getRate(rateObj.rate2025, shift.location, dept, map);
    if (!rateInfo) {
      rateInfo = getRate(rateObj.rate2026, shift.location, dept, map);
    }
  } else {
    // 時給表どおりの場合は、新しい表のみを探す
    rateInfo = getRate(rateObj.rate2026, shift.location, dept, map);
  }
  
  let finalLoc = shift.location;
  if (rateInfo) {
      finalLoc = rateInfo[1]; 
  } else {
    const rawKey = normalizeLocationName(shift.location);
    if (map[rawKey]) finalLoc = map[rawKey];
  }

  let block = "";
  block += `【${finalLoc}】`;
  if (!isHolidayMode) {
    block += ` ${shift.dayInfo || ""}`;
  }
  block += `\n${shift.start}-${shift.end}`;

  if (rateInfo) {
    const h = calculateHours(shift.start, shift.end);
    let rates = [];
    const timeLabels = ["09:00-13:00", "15:00-18:00", "18:00-21:00"];
    
    if (isHolidayMode || isWeekendOnly) {
      rates = [rateInfo[6], rateInfo[7], rateInfo[8]];
    } else {
      const idx = 3; 
      rates = [rateInfo[idx], rateInfo[idx+1], rateInfo[idx+2]];
    }

    const hours = [h.am, h.pm, h.nt]; 
    rates.forEach((rate, i) => {
      if (hours[i] > 0) {
        const currentRate = Number(rate) || 0; // ★空欄や文字の場合は0にする
        shiftPay += currentRate * hours[i];
        
        if (currentRate > 0) {
          const extra = currentRate - baseHourly;
          const extraStr = extra > 0 ? `＋各種手当${extra.toLocaleString()}円` : "";
          details.push(`（時給${currentRate.toLocaleString()}円（${timeLabels[i]}）／内訳：基本時給${baseHourly.toLocaleString()}円${extraStr}）`);
        } else {
          // ★時給が0円または空欄の場合は警告文にする（0円バグ防止）
          details.push(`（※${timeLabels[i]}の時給データが設定されていません）`);
        }
      }
    });
    
    block += `\n日給：${shiftPay.toLocaleString()}円\n`;
    block += details.join("\n");
  } else {
    block += `\n※エラー: 「${finalLoc}」の時給が見つかりません\n`;
  }
  return block;
}

function calculateHours(sStr, eStr) {
  const toMin = t => {
    const p = t.split(":");
    return parseInt(p[0]) * 60 + parseInt(p[1]);
  };
  const start = toMin(sStr);
  const end = toMin(eStr);
  
  const frames = [
    { name: 'am', s: 540, e: 780 },
    { name: 'pm', s: 900, e: 1080 },
    { name: 'nt', s: 1080, e: 1260 }
  ];
  
  let result = { am: 0, pm: 0, nt: 0 };
  
  frames.forEach(f => {
    const overlapS = Math.max(start, f.s);
    const overlapE = Math.min(end, f.e);
    if (overlapE > overlapS) {
      result[f.name] = (overlapE - overlapS) / 60;
    }
  });
  return result;
}

function getRate(rateData, loc, dept, fixMap) {
  if (!rateData || !loc) return null;

  const cleanLoc = normalizeLocationName(loc);
  const searchLoc = fixMap[cleanLoc] || cleanLoc;
  const normalizedSearchLoc = normalizeLocationName(searchLoc);
  
  const isPediatrics = (dept && dept.includes("小児"));

  let found = rateData.find(row => {
    const rawRName = (row[1] || "").toString();
    if (!rawRName) return false; 

    const rName = normalizeLocationName(rawRName); 
    const rDept = (row[2] || "").toString();
    
    if (!rName.includes(normalizedSearchLoc) && !normalizedSearchLoc.includes(rName)) return false;

    if (isPediatrics) {
      return rName.includes("小児") || rDept.includes("小児");
    } else {
      return (rName.includes("内科") || rDept.includes("内科")) || (!rName.includes("小児") && !rDept.includes("小児"));
    }
  });

  if (!found) {
    found = rateData.find(row => {
      const rawRName = (row[1] || "").toString();
      if (!rawRName) return false; 
      const rName = normalizeLocationName(rawRName);
      return rName.includes(normalizedSearchLoc);
    });
  }
  return found;
}

// ==================================================
// 【マスタ取得系】 キャッシュ付き
// ==================================================

// キャッシュ変数
let _cachedLocationMap = null; 
let _cachedGroupMap = null;

function fetchMasterData() {
  if (_cachedLocationMap && _cachedGroupMap) {
    return { map: _cachedLocationMap, groups: _cachedGroupMap };
  }
  
  const MASTER_ID = (typeof CONFIG !== 'undefined' && CONFIG.MASTER_SHEET_ID) 
                    ? CONFIG.MASTER_SHEET_ID 
                    : '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs'; 
  const SHEET_NAME = '拠点名';
  
  let map = {};        
  let groups = {};     
  let rawGroups = {}; 

  try {
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { map: {}, groups: {} };
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { map: {}, groups: {} };
    
    const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    
    data.forEach(row => {
      const formalName = String(row[0]).trim(); 
      const groupNameRaw = String(row[5]).trim();
      
      if (!formalName) return;
      
      map[normalizeLocationName(formalName)] = formalName;
      map[formalName] = formalName; 

      for (let i = 1; i < 5; i++) {
        const variant = String(row[i]).trim();
        if (variant) {
          map[normalizeLocationName(variant)] = formalName;
          map[variant] = formalName;
        }
      }
      
      let gName = "その他";
      if (groupNameRaw.includes("東京") || groupNameRaw.includes("関東第一") || groupNameRaw.includes("関東第二")) {
        gName = "東京";
      } else if (groupNameRaw.includes("神奈川")) {
        gName = "神奈川";
      } else if (groupNameRaw.includes("千葉")) {
        gName = "千葉";
      } else if (groupNameRaw.includes("埼玉")) {
        gName = "埼玉";
      } else if (groupNameRaw.includes("大阪") || groupNameRaw.includes("関西")) {
        gName = "大阪";
      } else if (groupNameRaw) {
        gName = groupNameRaw;
      }
      
      rawGroups[formalName] = gName;
    });
    
    const groupOrder = ["東京", "神奈川", "千葉", "埼玉", "大阪", "その他"];
    groupOrder.forEach(g => groups[g] = []); 
    
    for (const [loc, g] of Object.entries(rawGroups)) {
      if (!groups[g]) groups[g] = [];
      groups[g].push(loc);
    }
    
    for (const g in groups) {
      if (groups[g].length === 0) delete groups[g];
    }

    _cachedLocationMap = map;
    _cachedGroupMap = groups;
    
    return { map: map, groups: groups };

  } catch (e) {
    console.error("マスタ取得エラー: " + e.message);
    return { map: {}, groups: {} };
  }
}

function fetchLocationMap() {
  return fetchMasterData().map;
}

function getGroupedLocations() {
  return fetchMasterData().groups;
}

// ==================================================
// 【修正版】時給表データ取得ロジック
// ==================================================

const RATE_MASTER_SS_ID = '1eqejNaKWSuHVnRwxaGT-RHgOnlsHkcXYQ5J32B8T_XM';

function fetchRateData() {
  try {
    const ss = SpreadsheetApp.openById(RATE_MASTER_SS_ID);
    const rateSheet = ss.getSheetByName("2026年度（上期）"); 
    
    if (!rateSheet) {
      console.error(`❌ シート「2026年度（上期）」が見つかりません。ID: ${RATE_MASTER_SS_ID}`);
      return [];
    }
    
    return rateSheet.getDataRange().getValues();
    
  } catch (e) {
    console.error(`❌ 時給表取得エラー: ${e.message}`);
    return [];
  }
}

function fetchRateData2025() {
  try {
    const ss = SpreadsheetApp.openById(RATE_MASTER_SS_ID);
    const rateSheet = ss.getSheetByName("2025年度（年間）"); 
    
    if (!rateSheet) {
      console.error(`❌ シート「2025年度（年間）」が見つかりません。ID: ${RATE_MASTER_SS_ID}`);
      return [];
    }
    
    return rateSheet.getDataRange().getValues();
    
  } catch (e) {
    console.error(`❌ 2025年度データ取得エラー: ${e.message}`);
    return [];
  }
}