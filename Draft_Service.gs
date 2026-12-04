// ==================================================
// 【Draft_Service】文案作成・送信ロジック（定期非常勤）
// ==================================================

function showTermSelectionDialog() {
  // ※シート固定チェックを廃止。どこからでも起動可能に。
  const html = HtmlService.createTemplateFromFile('Draft_Term_UI').evaluate().setWidth(450).setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, '文案作成メニュー');
}

function executeDraftCreation(term) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // ★開いているシートに関係なく「定期」と「年度」が含まれるシートを探す
  const sheets = ss.getSheets();
  const mainSheet = sheets.find(s => s.getName().includes("定期") && s.getName().includes("年度"));
  if (!mainSheet) throw new Error("「定期〇〇年度」という名前のシートが見つかりません。");

  const isJokin = false;
  const isKamiki = (term === 'kamiki');

  let templateSheet = ss.getSheetByName("文案テンプレート");
  if (!templateSheet) throw new Error(`「文案テンプレート」シートが見つかりません。`);
  const targetCell = isKamiki ? "B2" : "C2"; 
  const templateText = templateSheet.getRange(targetCell).getValue();
  if (!templateText || templateText.length < 5) throw new Error("テンプレートが空です。");

  const termName = isKamiki ? "上期" : "下期";
  const contractPeriod = isKamiki ? "2026年4月1日～2026年9月30日" : "2026年10月1日～2027年03月31日";

  // ★通常時給(2026)と特別時給(2025)の両方を取得
  const rateData = fetchRateData(); 
  if (!rateData) throw new Error("時給表データの取得に失敗しました。");
  const rateData2025 = fetchRateData2025();

  const draftSheet = getOrCreateSheet(CONFIG.DRAFT_SHEET_NAME);
  const colMap = getHeaderMap(mainSheet);
  if (!colMap) throw new Error("ヘッダー行が読み取れませんでした。");

  const idx = {
    modify: colMap['内容修正'] ? colMap['内容修正'] - 1 : -1,
    send: colMap[CONFIG.HEADERS.SEND_STATUS] ? colMap[CONFIG.HEADERS.SEND_STATUS] - 1 : -1,  
    rateType: colMap[CONFIG.HEADERS.RATE_TYPE] ? colMap[CONFIG.HEADERS.RATE_TYPE] - 1 : -1, 
    writer: colMap['記載担当者'] ? colMap['記載担当者'] - 1 : -1,
    contact: colMap[CONFIG.HEADERS.SENDER] ? colMap[CONFIG.HEADERS.SENDER] - 1 : -1,      
    method: colMap[CONFIG.HEADERS.METHOD] ? colMap[CONFIG.HEADERS.METHOD] - 1 : -1,        
    name: colMap[CONFIG.HEADERS.NAME] ? colMap[CONFIG.HEADERS.NAME] - 1 : -1,
    dept: colMap[CONFIG.HEADERS.DEPT] ? colMap[CONFIG.HEADERS.DEPT] - 1 : -1,
    holiday: colMap[CONFIG.HEADERS.HOLIDAY] ? colMap[CONFIG.HEADERS.HOLIDAY] - 1 : -1,
    yearEnd: colMap[CONFIG.HEADERS.YEAREND] ? colMap[CONFIG.HEADERS.YEAREND] - 1 : -1
  };
   
  let shiftIdx = -1;
  for (const key in colMap) {
    if (key.includes(CONFIG.HEADERS.SHIFT_KEYWORD)) {
      shiftIdx = colMap[key] - 1;
      break;
    }
  }
  if (shiftIdx === -1) throw new Error(`必須列「${CONFIG.HEADERS.SHIFT_KEYWORD}」が見つかりません。見出し名を確認してください。`);

  const data = mainSheet.getDataRange().getValues(); 
  const existingNames = getExistingDraftNames(draftSheet); 
  let count = 0;

  for (let i = 1; i < data.length; i++) {
    const rowData = data[i];
    
    // 必須列が存在しない場合はエラー回避
    if (idx.modify === -1 || idx.send === -1 || idx.rateType === -1) continue;

    // ★「時給表どおり」だけでなく「特別時給」も対象にする
    const isTarget = 
      rowData[idx.modify] === '修正済' &&
      rowData[idx.send] === '連絡許可' &&
      (rowData[idx.rateType] === '時給表どおり' || rowData[idx.rateType] === '特別時給') &&
      rowData[idx.writer] !== "" &&  
      rowData[idx.contact] !== "" && 
      rowData[idx.method] === 'メール';

    if (isTarget) {
      const name = rowData[idx.name];
      if (existingNames.includes(name)) continue;

      try {
        const dept = (idx.dept !== -1) ? rowData[idx.dept] : "";
        const shiftText = rowData[shiftIdx];
        const sender = rowData[idx.contact]; 
        const holidayFlag = (idx.holiday !== -1) ? rowData[idx.holiday] : "";
        const yearEndFlag = (idx.yearEnd !== -1) ? rowData[idx.yearEnd] : "";

        const shiftInfo = parseShiftText(shiftText, dept); 
        
        if (shiftInfo) {
          const isSpecialRate = (rowData[idx.rateType] === '特別時給');

          const emailBody = generateEmailBody(
            templateText, 
            { name, sender, dept, shiftInfo, holidayFlag, yearEndFlag, contractPeriod, termName, isJokin, isSpecialRate },
            { rate2026: rateData, rate2025: rateData2025 } // 両方の時給表を渡す
          );
          draftSheet.appendRow([name, emailBody]);
          count++;
        }
      } catch (e) {
        console.error(`${name}様の作成エラー: ${e.message}`);
      }
    }
  }
   
  if (count > 0) {
    return `${count}件の文案を作成しました`;
  } else {
    return "条件（修正済/連絡許可/時給表どおりor特別時給/担当者あり/メール）に一致するデータがありませんでした。";
  }
}