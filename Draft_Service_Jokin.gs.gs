// ==================================================
// 【Draft_Service_Jokin】常勤用の文案作成ロジック
// ==================================================

/**
 * メニューから呼ばれるUI表示関数
 */
function showJokinDraftDialog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // 常勤シートの存在チェック
  const sheets = ss.getSheets();
  const jokinSheet = sheets.find(s => s.getName().includes("常勤") && s.getName().includes("年度") && !s.getName().includes("定期"));
  
  if (!jokinSheet) {
    ui.alert("⚠️ エラー", "「常勤〇〇年度」という名前が含まれるシートが見つかりません。", ui.ButtonSet.OK);
    return;
  }

  // HTMLポップアップを表示
  const html = HtmlService.createTemplateFromFile('Draft_Jokin_UI').evaluate().setWidth(500).setHeight(600);
  ui.showModalDialog(html, '🏢 常勤用文案作成メニュー');
}

/**
 * UI（HTML）から呼ばれる「対象者リスト」を取得する関数
 */
function getJokinTargetDoctors() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const jokinSheet = sheets.find(s => s.getName().includes("常勤") && s.getName().includes("年度") && !s.getName().includes("定期"));
  if (!jokinSheet) return { error: "常勤シートが見つかりません。" };

  const headers = jokinSheet.getRange(1, 1, 1, jokinSheet.getLastColumn()).getValues()[0];
  
  // 似た名前の列の誤取得を防ぐため、完全一致を優先して探すロジックに変更
  const findCol = (keywords) => {
    for (let i = 0; i < headers.length; i++) {
      if (keywords.some(k => String(headers[i]) === k)) return i;
    }
    for (let i = 0; i < headers.length; i++) {
      if (keywords.some(k => String(headers[i]).includes(k))) return i;
    }
    return -1;
  };

  // 新しいヘッダー名に更新
  const idx = {
    status: findCol(["シフト修正完了"]),
    name: findCol(["医師名"]),
    monthly: findCol(["【常勤】基本給加算込(労働条件情報（履歴）)"]),
    yearly: findCol(["年収(労働条件情報（履歴）)"]), 
    base: findCol(["【常勤】基本給加算込"]),
    extra: findCol(["【常勤】内加算手当(労働条件情報（履歴）)"]),
    role: findCol(["役職手当（人事設定）(給与支給単価)"])
  };

  if (Object.values(idx).includes(-1)) {
    return { error: "必須列が見つかりません。見出し名を確認してください。" };
  }

  // 作成済みリストの取得
  const draftSheet = getOrCreateSheet("常勤文案");
  const existingNames = getExistingDraftNames(draftSheet);

  const data = jokinSheet.getDataRange().getValues();
  let targetDoctors = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[idx.status] !== "完了") continue; // 完了のみ
    
    // 金額5つ入力チェック
    const valMonthly = row[idx.monthly];
    const valYearly = row[idx.yearly];
    const valBase = row[idx.base];
    const valExtra = row[idx.extra];
    const valRole = row[idx.role];
    if (!(valMonthly !== "" && valYearly !== "" && valBase !== "" && valExtra !== "" && valRole !== "")) continue;

    const name = row[idx.name];
    if (!name) continue;

    // ★ すでに文案がある場合はリストに出さない
    if (existingNames.includes(name)) continue;

    if (!targetDoctors.includes(name)) {
      targetDoctors.push(name);
    }
  }

  return { doctors: targetDoctors };
}

/**
 * UI（HTML）から呼ばれる、選択された医師だけの文案作成実行関数
 */
function executeJokinDraftCreationSelected(selectedNames, senderName) {
  if (!selectedNames || selectedNames.length === 0) throw new Error("対象者が選択されていません。");
  if (!senderName) throw new Error("送信者名が入力されていません。");

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const jokinSheet = sheets.find(s => s.getName().includes("常勤") && s.getName().includes("年度") && !s.getName().includes("定期"));
  
  // テンプレートの取得
  const templateSheet = ss.getSheetByName("文案テンプレート");
  const tempHeaders = templateSheet.getRange(1, 1, 1, templateSheet.getLastColumn()).getValues()[0];
  let tempColIdx = -1;
  for (let i = 0; i < tempHeaders.length; i++) {
    if (String(tempHeaders[i]).includes("常勤用テンプレ") || String(tempHeaders[i]).includes("常勤")) {
      tempColIdx = i + 1; break;
    }
  }
  const templateText = templateSheet.getRange(2, tempColIdx).getValue();

  // 列の特定
  const headers = jokinSheet.getRange(1, 1, 1, jokinSheet.getLastColumn()).getValues()[0];
  
  // こちらも完全一致優先に変更
  const findCol = (keywords) => {
    for (let i = 0; i < headers.length; i++) {
      if (keywords.some(k => String(headers[i]) === k)) return i;
    }
    for (let i = 0; i < headers.length; i++) {
      if (keywords.some(k => String(headers[i]).includes(k))) return i;
    }
    return -1;
  };

  // 新しいヘッダー名に更新
  const idx = {
    name: findCol(["医師名"]),
    shift: findCol(["勤務備考"]),
    monthly: findCol(["【常勤】基本給加算込(労働条件情報（履歴）)"]),
    yearly: findCol(["年収(労働条件情報（履歴）)"]), 
    base: findCol(["【常勤】基本給加算込"]),
    role: findCol(["役職手当（人事設定）(給与支給単価)"])
  };

  const draftSheet = getOrCreateSheet("常勤文案");
  const data = jokinSheet.getDataRange().getValues();
  let count = 0;

  const formatMoney = (val) => {
    if (val === "" || val === null || val === undefined) return "0円";
    const numStr = String(val).replace(/[^\d.-]/g, '');
    const num = Number(numStr);
    return isNaN(num) || numStr === "" ? String(val) : num.toLocaleString() + "円";
  };

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const name = row[idx.name];
    
    // ★ 画面で選択された医師のみ処理
    if (selectedNames.includes(name)) {
      const shift = (idx.shift !== -1) ? row[idx.shift] : "";
      
      let body = templateText
        .replace(/\${doctorName}/g, name)
        .replace(/\${senderName}/g, senderName)
        .replace(/\${location}/g, shift)
        .replace(/\${年収}/g, formatMoney(row[idx.yearly]))
        .replace(/\${月給総額}/g, formatMoney(row[idx.monthly]))
        .replace(/\${基本給}/g, formatMoney(row[idx.base]))
        .replace(/\${役職手当}/g, formatMoney(row[idx.role]));

      draftSheet.appendRow([name, body]);
      
      // 処理した名前を配列から消す（重複出力防止）
      const index = selectedNames.indexOf(name);
      selectedNames.splice(index, 1);
      count++;
    }
  }

  return `${count}件の文案を作成しました！（送信者名：${senderName}）`;
}