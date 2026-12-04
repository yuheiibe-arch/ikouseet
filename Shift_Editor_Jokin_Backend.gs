// ==================================================
// 【Shift_Editor_Jokin_Backend】常勤用バックエンド処理
// ==================================================

/**
 * 1. 常勤医師のリストを取得
 */
function getJokinDoctorList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  // 柔軟な列検索
  const nameIdx = headers.findIndex(h => h.toString().trim() === "医師名" || h.toString().includes("氏名"));
  
  // ★修正: ステータス判定から「年度内変更」を除外し、誤判定を防止
  const statusIdx = headers.findIndex(h => ["対応状況", "ステータス"].some(k => h.toString().includes(k)));
    
  if (nameIdx === -1) throw new Error("「医師名」列が見つかりません");

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    
  return data.map((row, i) => ({
    rowIndex: i + 2,
    name: row[nameIdx],
    status: (statusIdx !== -1) ? row[statusIdx] : ""
  })).filter(d => d.name);
}

/**
 * 2. 指定行の常勤医師データを取得（UI起動・医師切替時に使用）
 */
function getJokinDoctorDataByRow(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

  const sheetName = sheet.getName();
  const yearMatch = sheetName.match(/20[0-9]{2}/);
  const detectedYear = yearMatch ? yearMatch[0] : "2026";

  const findVal = (keywords) => {
    const idx = headers.findIndex(h => keywords.some(k => h.toString().trim() === k || h.toString().includes(k)));
    return idx >= 0 ? rowData[idx] : "";
  };
    
  const formatDate = (val) => {
    if (val instanceof Date) {
      return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy/MM/dd");
    }
    return val;
  };
  
  // 表示用フォーマット（有/無 -> あり/なし）
  const formatFlag = (val) => {
    if (!val || val === "-" || val === "") return "なし";
    const strVal = val.toString().trim();
    if (strVal === "有" || strVal === "あり" || strVal === "true" || strVal === "管理") return "あり";
    return "なし";
  };

  const kinmuBiko = findVal([
    "勤務備考", 
    `${detectedYear}年度提案シフト`, 
    "提案シフト"
  ]);
  
  // マスタデータ取得
  let locations = {};
  let locMap = {};
  try {
    if (typeof fetchMasterData === 'function') {
      const master = fetchMasterData(); 
      locations = master.groups;
      locMap = master.map;
    }
  } catch(e) {
    console.warn("マスタデータ取得失敗:", e);
  }

  return {
    rowIndex: rowIndex,
    targetYear: detectedYear, 
    
    name: findVal(["医師名", "氏名"]),
    joinDate: formatDate(findVal(["入職日"])),
    specialty: findVal(["専門"]),
    mainDuty: findVal(["主務"]),
    weeklyHours: findVal(["週労働", "契約コマ数"]),
    
    managerStatus: formatFlag(findVal(["管理医師"])),
    holiday: formatFlag(findVal(["祝日"])),
    yearEnd: formatFlag(findVal(["年末年始"])),

    currentShift: kinmuBiko,
    status: findVal(["対応状況", "ステータス"]),
    
    locations: locations,
    locMap: locMap
  };
}

/**
 * 3. ウィザードからの保存（シフト＋属性を一括更新）
 */
function saveJokinWizardData(rowIndex, shiftText, attributes) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const colMap = getHeaderMap(sheet); 
  
  // 1. シフト保存
  const shiftCol = findColByKeywords(colMap, ["勤務備考", "提案シフト"]);
  if (shiftCol !== -1) {
    sheet.getRange(rowIndex, shiftCol).setValue(shiftText);
  } else {
    throw new Error("保存先の「勤務備考」または「提案シフト」列が見つかりません");
  }

  // 2. 属性保存
  if (attributes) {
    const holidayCol = findColByKeywords(colMap, ["祝日"]);
    const yearendCol = findColByKeywords(colMap, ["年末年始"]);
    
    const valHol = formatFlagForSave(attributes.holiday);
    const valYear = formatFlagForSave(attributes.yearend);
    
    if (holidayCol !== -1) sheet.getRange(rowIndex, holidayCol).setValue(valHol);
    if (yearendCol !== -1) sheet.getRange(rowIndex, yearendCol).setValue(valYear);
  }

  // ★★★ 追加機能: 最新期間の実働時間を「週労働」に自動反映 (表示形式強制補正) ★★★
  try {
    const blocks = parseTextToBlocksGAS(shiftText);
    if (blocks.length > 0) {
      const latestBlock = blocks[blocks.length - 1]; // 最後のブロックを取得
      const parsed = parseBlockContent(latestBlock.content);
      const totalMins = Object.values(parsed.days).reduce((a, b) => a + b, 0);
      
      const hoursCol = findColByKeywords(colMap, ["週労働", "契約コマ数"]);
      if (hoursCol !== -1) {
        const range = sheet.getRange(rowIndex, hoursCol);
        if (totalMins > 0) {
          const weeklyHours = Math.round((totalMins / 60) * 10) / 10;
          range.setValue(weeklyHours);
          // 20.5などの小数を四捨五入させず、そのまま表示させる設定
          range.setNumberFormat("0.#"); 
        } else {
          range.setValue("");
        }
      }
    }
  } catch (e) {
    console.error("週労働の自動計算エラー:", e.message);
  }

  // Q列以降への自動計算・展開
  try {
    expandShiftToColumns(sheet, rowIndex, shiftText);
  } catch (e) {
    console.error("列展開エラー(保存処理は継続):", e.message);
  }

  // 3. ステータス更新
  updateStatusColumns(sheet, rowIndex, colMap);
}

/**
 * 4. 常勤医師の属性（主務、祝日など）のみを保存
 */
function saveJokinAttributes(rowIndex, attrData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const colMap = getHeaderMap(sheet);
    
  const targets = [
    { key: "主務", val: attrData.duty },
    { key: "管理医師", val: attrData.manager }, 
    { key: "祝日", val: formatFlagForSave(attrData.holiday) },
    { key: "年末年始", val: formatFlagForSave(attrData.yearend) }
  ];

  targets.forEach(item => {
    const colIdx = findColByKeywords(colMap, [item.key]);
    if (colIdx !== -1) {
      sheet.getRange(rowIndex, colIdx).setValue(item.val);
    }
  });
  
  updateStatusColumns(sheet, rowIndex, colMap);
}

/**
 * 5. 常勤医師のシフト（勤務備考）を簡易保存
 */
function saveJokinShiftData(rowIndex, text, mode) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const colMap = getHeaderMap(sheet);

  const targetCol = findColByKeywords(colMap, ["勤務備考", "提案シフト"]);
  if (targetCol === -1) throw new Error("保存先の列が見つかりません");

  let finalText = text;
  if (mode === 'append') {
    const current = sheet.getRange(rowIndex, targetCol).getValue();
    if (current) finalText = current + "\n\n" + text;
  }

  sheet.getRange(rowIndex, targetCol).setValue(finalText);

  // ★★★ 追加機能: 最新期間の実働時間を「週労働」に自動反映 (表示形式強制補正) ★★★
  try {
    const blocks = parseTextToBlocksGAS(finalText);
    if (blocks.length > 0) {
      const latestBlock = blocks[blocks.length - 1]; 
      const parsed = parseBlockContent(latestBlock.content);
      const totalMins = Object.values(parsed.days).reduce((a, b) => a + b, 0);
      
      const hoursCol = findColByKeywords(colMap, ["週労働", "契約コマ数"]);
      if (hoursCol !== -1) {
        const range = sheet.getRange(rowIndex, hoursCol);
        if (totalMins > 0) {
          const weeklyHours = Math.round((totalMins / 60) * 10) / 10;
          range.setValue(weeklyHours);
          range.setNumberFormat("0.#");
        } else {
          range.setValue("");
        }
      }
    }
  } catch (e) {
    console.error("週労働の自動計算エラー:", e.message);
  }
  
  try {
    expandShiftToColumns(sheet, rowIndex, finalText);
  } catch (e) {
    console.error("列展開エラー:", e.message);
  }

  updateStatusColumns(sheet, rowIndex, colMap);
}


// --- 共通ヘルパー関数 ---

function formatFlagForSave(val) {
  if (val === true) return "有";
  if (!val) return "無"; 
  
  const str = val.toString().trim();
  if (str === "あり" || str === "有" || str === "true") return "有";
  return "無";
}

function updateStatusColumns(sheet, rowIndex, colMap) {
  const dateCol = findColByKeywords(colMap, ["連絡日", "更新日"]);
  if (dateCol !== -1) {
    sheet.getRange(rowIndex, dateCol).setValue(new Date());
  }
  
  const statusCol = findColByKeywords(colMap, ["対応状況", "ステータス"]);
  if (statusCol !== -1) {
    sheet.getRange(rowIndex, statusCol).setValue("完了");
  }
}

function getHeaderMap(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => {
    if (h) map[h.toString().trim()] = i + 1; 
  });
  return map;
}

function findColByKeywords(colMap, keywords) {
  for (const key of keywords) {
    if (colMap[key]) return colMap[key];
    for (const h in colMap) {
      if (keywords.some(k => h.includes(k))) {
        return colMap[h];
      }
    }
  }
  return -1;
}

// ==================================================
// 【計算ロジック】 Q列以降の自動展開
// ==================================================

function expandShiftToColumns(sheet, rowIndex, fullText) {
  if (!sheet || !rowIndex) return;

  const blocks = parseTextToBlocksGAS(fullText);
  const maxBlocks = 3;
  const colsPerBlock = 9;
  let flatValues = [];

  for (let i = 0; i < maxBlocks; i++) {
    const block = blocks[i]; 

    if (block) {
      const parsed = parseBlockContent(block.content);
      flatValues.push(block.header);

      ["月", "火", "水", "木", "金", "土", "日"].forEach(day => {
        const mins = parsed.days[day] || 0;
        if (mins > 0) {
          flatValues.push((mins / 60) + "h");
        } else {
          flatValues.push("休");
        }
      });

      const totalMins = Object.values(parsed.days).reduce((a, b) => a + b, 0);
      flatValues.push((totalMins / 60) + "h");

    } else {
      for (let k = 0; k < colsPerBlock; k++) {
        flatValues.push("");
      }
    }
  }

  const startCol = 17; 
  sheet.getRange(rowIndex, startCol, 1, flatValues.length).setValues([flatValues]);
}

/** [Helper] ブロック内の稼働分数を集計 */
function parseBlockContent(content) {
  const dayMinutes = { "月": 0, "火": 0, "水": 0, "木": 0, "金": 0, "土": 0, "日": 0 };
  if (!content) return { days: dayMinutes };

  const lines = content.split("\n");
  lines.forEach(line => {
    const match = line.match(/([月火水木金土日])曜日?.*[:：]\s*(\d{1,2}:\d{2})\s*[～~]\s*(\d{1,2}:\d{2})/);
    if (match) {
      const day = match[1];
      const start = match[2];
      const end = match[3];
      const mins = calculateDurationGAS(start, end);
      if (dayMinutes[day] !== undefined) {
        dayMinutes[day] += mins;
      }
    }
  });
  return { days: dayMinutes };
}

/** [Helper] テキストを期間ブロックに分割 */
function parseTextToBlocksGAS(text) {
  if (!text) return [];
  const headerRegex = /(\d{4}[\/\.]\d{1,2}[\/\.]\d{1,2}\s*[～~]\s*[\d\/\.～~]*)/g;
  const parts = text.split(headerRegex);
  const blocks = [];
  for (let i = 1; i < parts.length; i += 2) {
    blocks.push({ header: parts[i].trim(), content: parts[i+1] ? parts[i+1].trim() : "" });
  }
  if (blocks.length === 0 && text.trim().length > 0) {
    blocks.push({ header: "(期間指定なし)", content: text.trim() });
  }
  return blocks;
}

/** [Helper] 時間計算 (休憩除外ロジック含む) */
function calculateDurationGAS(startStr, endStr) {
  const parseMins = (str) => {
    const parts = str.split(":").map(Number);
    return parts[0] * 60 + parts[1];
  };
  const start = parseMins(startStr);
  const end = parseMins(endStr);
  
  let duration = end - start;
  if (duration < 0) duration += 24 * 60; 

  const breakStart = 13 * 60; 
  const breakEnd = 15 * 60;   
  const overlapStart = Math.max(start, breakStart);
  const overlapEnd = Math.min(end, breakEnd);
  
  if (overlapEnd > overlapStart) {
    duration -= (overlapEnd - overlapStart);
  }
  return duration;
}