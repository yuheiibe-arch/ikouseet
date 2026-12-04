// ==================================================
// 【Launcher】エディタ起動ロジック一式（完全版・サイズ維持）
// ==================================================

/**
 * 0. 外部（医師情報側）からのエントリーポイント
 */
function openSystemSelector() {
  showSheetSelector();
}

/**
 * 1. シート選択ポップアップを表示する関数
 */
function showSheetSelector() {
  // ファイル名は、原本にあるHTML名（Sheet_Selector または Shift_Sheet_Selector）に合わせてください
  const html = HtmlService.createTemplateFromFile('Sheet_Selector')
    .evaluate()
    .setWidth(450) // POPの幅
    .setHeight(500); // POPの高さ
  SpreadsheetApp.getUi().showModalDialog(html, '編集するシートを選択してください');
}

/**
 * 2. フロント側(Sheet_Selector)から呼ばれるシート一覧取得
 * ★動的判定：シート名に「常勤」または「定期非常勤」を含む年度シートを全て抽出
 */
function getTargetSheetsList() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const list = [];
  
  // 正規表現：シート名に「常勤」または「定期非常勤」が含まれるものを判定
  const regex = /(常勤|定期非常勤).*年度/;
  
  sheets.forEach(sheet => {
    const name = sheet.getName();
    
    if (regex.test(name)) {
      let type = "unknown";
      
      /**
       * 【重要】判定順序
       * 「定期非常勤」を先に判定して誤判定を防止
       */
      if (name.includes("定期非常勤")) {
        type = "parttime";
      } else if (name.includes("常勤")) {
        type = "jokin";
      }
      
      list.push({
        name: name,
        type: type,
        displayName: name,
        originalName: name
      });
    }
  });
  
  // 年度順（降順）に並べ替えて返す
  return list.sort((a, b) => b.name.localeCompare(a.name));
}

/**
 * 3. 選択されたシートをアクティブにして、適切なエディタを開く
 */
function launchEditorForSheet(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) throw new Error("シートが見つかりません: " + sheetName);
  
  // 選択したシートをアクティブにする
  ss.setActiveSheet(sheet);
  
  // シート名に基づいてエディタを分岐起動
  if (sheetName.includes("定期非常勤")) {
    openPartTimeEditor();
  } else if (sheetName.includes("常勤")) {
    openJokinEditor();
  } else {
    throw new Error("エディタを判定できません。シート名を確認してください。");
  }
}

/**
 * 4. 非常勤用エディタの表示（★サイズ 2400x1600 を維持）
 */
function openPartTimeEditor() {
  const fileName = 'Shift_Editor_UI'; 
  try {
    const html = HtmlService.createTemplateFromFile(fileName)
      .evaluate()
      .setTitle('契約修正エディタ（定期非常勤）')
      .setWidth(2400) // 厳守
      .setHeight(1600); // 厳守
    SpreadsheetApp.getUi().showModalDialog(html, " "); // ダイアログとして表示
  } catch (e) {
    throw new Error("ファイル '" + fileName + "' が見つかりません。");
  }
}

/**
 * 5. 常勤用エディタの表示（★サイズ 2400x1600 を維持）
 */
function openJokinEditor() {
  const fileName = 'Shift_Editor_Jokin_UI'; 
  
  try {
    const html = HtmlService.createTemplateFromFile(fileName)
      .evaluate()
      .setTitle('契約修正エディタ（常勤）')
      .setWidth(2400) // 厳守
      .setHeight(1600); // 厳守
    SpreadsheetApp.getUi().showModalDialog(html, " ");
  } catch (e) {
    throw new Error("ファイル '" + fileName + "' が見つかりません。");
  }
}

/**
 * 6. クライアント側から「戻る」ボタンで呼ばれる処理
 */
function backToSelector() {
  showSheetSelector();
}

/**
 * HTML読み込み用共通関数
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}