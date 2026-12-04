// ==================================================
// 【Shift_Editor_Backend】定期非常勤用バックエンド
// ==================================================

// 医師リスト取得（非常勤用）
function getDoctorList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  // 列特定
  // CONFIGが定義されていない場合のフォールバックも考慮
  const nameHeader = (typeof CONFIG !== 'undefined' && CONFIG.HEADERS && CONFIG.HEADERS.NAME) ? CONFIG.HEADERS.NAME : "医師名";
  const nameIdx = headers.findIndex(h => h.includes(nameHeader));
  
  // ステータス列特定
  const statusIdx = headers.findIndex(h => h.includes("対応状況") || h.includes("内容修正") || h.includes("ステータス"));
  
  if (nameIdx === -1) throw new Error("医師名列が見つかりません");

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  return data.map((row, i) => ({
    rowIndex: i + 2,
    name: row[nameIdx],
    status: (statusIdx !== -1) ? row[statusIdx] : ""
  })).filter(d => d.name);
}

// 行番号から医師データを取得（非常勤用）
function getDoctorDataByRow(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

  const findVal = (keywords) => {
    const keys = Array.isArray(keywords) ? keywords : [keywords];
    const idx = headers.findIndex(h => keys.some(k => h && h.toString().includes(k)));
    return idx >= 0 ? rowData[idx] : "";
  };
  
  const formatFlag = (val) => {
    if (!val || val === "-" || val === "") return "なし";
    if (val === "有" || val === "あり" || val === true) return "あり";
    return val;
  };

  // 外部関数を利用してマスタデータを取得
  let rateMaster = [], rateMaster2025 = [], locations = {}, locMap = {};
  try {
    if (typeof fetchRateData === 'function') rateMaster = fetchRateData();
    if (typeof fetchRateData2025 === 'function') rateMaster2025 = fetchRateData2025();
    if (typeof getGroupedLocations === 'function') locations = getGroupedLocations();
    if (typeof fetchLocationMap === 'function') locMap = fetchLocationMap();
  } catch(e) {
    console.warn("マスタデータ取得エラー:", e);
  }

  // シフトデータの取得
  const shiftKeyword = (typeof CONFIG !== 'undefined' && CONFIG.HEADERS) ? CONFIG.HEADERS.SHIFT_KEYWORD : "提案シフト";
  const savedDraft = findVal([shiftKeyword, "提案シフト", "勤務備考"]);
  const currentShiftRaw = findVal(["現行シフト", "シフト", "2025年度シフト", "現在シフト"]);
  
  // 属性データの取得 (祝日、年末年始)
  const holiday = formatFlag(findVal(["祝日"]));
  const yearend = formatFlag(findVal(["年末年始"]));

  return {
    rowIndex: rowIndex,
    name: findVal(["医師名", "氏名"]),
    department: findVal(["専門", "診療科"]), // ★修正：画面側（PT_Main）の変数名と完全に一致させました
    
    proposalShift: savedDraft, 
    currentShift: currentShiftRaw || savedDraft, 
    
    holiday: holiday,
    yearEnd: yearend,

    sendStatus: findVal(["送信連絡", "連絡許可"]),
    
    locations: locations,
    rates2026: rateMaster,
    rates2025: rateMaster2025,
    locMap: locMap
  };
}

/**
 * ウィザードからの保存（定期非常勤用）
 * シフトと属性（祝日・年末年始）を一括保存します
 */
function savePartTimeWizardData(rowIndex, shiftText, attributes) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  // 1. シフト保存
  const shiftKeyword = (typeof CONFIG !== 'undefined' && CONFIG.HEADERS) ? CONFIG.HEADERS.SHIFT_KEYWORD : "提案シフト";
  const shiftKeywords = [shiftKeyword, "提案シフト", "勤務備考"];
  let shiftCol = -1;
  
  for (const key of shiftKeywords) {
    const idx = headers.findIndex(h => h && h.toString().includes(key));
    if (idx !== -1) {
      shiftCol = idx + 1;
      break;
    }
  }
  
  if (shiftCol !== -1) {
    sheet.getRange(rowIndex, shiftCol).setValue(shiftText);
  }

  // 2. 属性保存 (祝日、年末年始)
  if (attributes) {
    const holidayIdx = headers.findIndex(h => h && h.toString().includes("祝日"));
    const yearendIdx = headers.findIndex(h => h && h.toString().includes("年末年始"));
    
    if (holidayIdx !== -1 && attributes.holiday) {
      sheet.getRange(rowIndex, holidayIdx + 1).setValue(attributes.holiday);
    }
    if (yearendIdx !== -1 && attributes.yearend) {
      sheet.getRange(rowIndex, yearendIdx + 1).setValue(attributes.yearend);
    }
  }

  // 3. ステータス更新
  const statusIdx = headers.findIndex(h => h && (h.toString().includes("対応状況") || h.toString().includes("内容修正") || h.toString().includes("ステータス")));
  if (statusIdx !== -1) {
    sheet.getRange(rowIndex, statusIdx + 1).setValue("修正済");
  }
  
  // 4. 更新日
  const dateIdx = headers.findIndex(h => h && (h.toString().includes("連絡日") || h.toString().includes("更新日")));
  if (dateIdx !== -1) {
    sheet.getRange(rowIndex, dateIdx + 1).setValue(new Date());
  }
}

// 既存のシフト保存（メイン画面からの保存用）★修正版
function saveShiftData(rowIndex, text, mode, sendPermission, sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // 指定されたシート名があればそれを使用し、なければ現在開いているシートを使用
  const sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
  if (!sheet) throw new Error("対象のシートが見つかりません");

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  const shiftKeyword = (typeof CONFIG !== 'undefined' && CONFIG.HEADERS) ? CONFIG.HEADERS.SHIFT_KEYWORD : "提案シフト";
  
  // ★修正：「提案シフト」に加えて「勤務備考」も検索対象に追加
  const targetColIdx = headers.findIndex(h => h && (
    h.toString().includes(shiftKeyword) || 
    h.toString().includes("提案シフト") || 
    h.toString().includes("勤務備考")
  ));
  
  const statusColIdx = headers.findIndex(h => h && (h.toString().includes("対応状況") || h.toString().includes("内容修正")));
  const sendColIdx = headers.findIndex(h => h && (h.toString().includes("送信連絡") || h.toString().includes("連絡許可")));

  if (targetColIdx === -1) throw new Error(`保存先の列（${shiftKeyword} または 勤務備考）が見つかりません`);

  const targetCol = targetColIdx + 1;

  if (mode === 'append') {
    const current = sheet.getRange(rowIndex, targetCol).getValue();
    const newText = current ? (current + "\n\n" + text) : text;
    sheet.getRange(rowIndex, targetCol).setValue(newText);
  } else {
    sheet.getRange(rowIndex, targetCol).setValue(text);
  }
  
  if (statusColIdx !== -1) {
    sheet.getRange(rowIndex, statusColIdx + 1).setValue("修正済");
  }
  
  if (sendColIdx !== -1) {
    sheet.getRange(rowIndex, sendColIdx + 1).setValue(sendPermission ? "連絡許可" : "保留");
  }
  
  // 更新日
  const dateIdx = headers.findIndex(h => h && (h.toString().includes("連絡日") || h.toString().includes("更新日")));
  if (dateIdx !== -1) {
    sheet.getRange(rowIndex, dateIdx + 1).setValue(new Date());
  }
  
  return "保存完了";
}