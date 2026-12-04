/**
 * エディタ起動のメイン関数
 * @param {string} sheetName - 呼び出し元のシート名（医師情報側から渡される）
 */
function openEditor(sheetName) {
  const ui = SpreadsheetApp.getUi();
  
  // 引数がなければアクティブシート名を取得（原本でテストする時用）
  if (!sheetName) {
    sheetName = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName();
  }

  // 1. シート名による分岐判定
  let templateName = "";
  let dialogTitle = "";

  if (sheetName.includes("定期非常勤")) {
    // 定期非常勤の場合
    templateName = "Shift_Editor_UI";
    dialogTitle = "📝 定期非常勤 契約エディタ (" + sheetName + ")";
  } else if (sheetName.includes("常勤")) {
    // 常勤の場合
    templateName = "Shift_Editor_Jokin_UI";
    dialogTitle = "📝 常勤 契約エディタ (" + sheetName + ")";
  } else {
    // どちらでもない場合（エラー）
    ui.alert("⚠️ 起動エラー", 
      "このシートは契約エディタの対象外です。\nシート名に「常勤」または「定期非常勤」が含まれているか確認してください。", 
      ui.ButtonSet.OK);
    return;
  }

  // 2. HTMLの生成とサイズ指定（大画面化）
  try {
    const html = HtmlService.createTemplateFromFile(templateName)
      .evaluate()
      .setWidth(1600)  // ★幅を大きく（推奨サイズ）
      .setHeight(900)  // ★高さを画面いっぱいに
      .setSandboxMode(HtmlService.SandboxMode.IFRAME);

    // 3. ダイアログを表示
    ui.showModalDialog(html, dialogTitle);

  } catch (e) {
    ui.alert("システムエラー", 
      "画面の読み込みに失敗しました。\n詳細: " + e.message, 
      ui.ButtonSet.OK);
  }
}

// （HTMLから呼ばれるinclude関数もここに置いておくと安全です）
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}