// ==================================================
// 【Config】全体設定
// ==================================================
const CONFIG = {
  // 外部時給表ファイル
  RATE_SHEET_ID: '1eqejNaKWSuHVnRwxaGT-RHgOnlsHkcXYQ5J32B8T_XM', 
  RATE_SHEET_NAME: '2026年度（上期）', 
  
  // 文案・テンプレシート名
  DRAFT_SHEET_NAME: '文案',
  TEMPLATE_SHEET_NAME: '文案テンプレート',

  // ヘッダー名定義（列特定用）
  HEADERS: {
    NAME: '医師名',             
    DEPT: '専門',               
    HOLIDAY: '祝日',            
    YEAREND: '年末年始',        
    
    // シフト列キーワード
    SHIFT_KEYWORD: '提案シフト', 
    
    SEND_STATUS: '送信連絡',  
    CONFIRM_STATUS: '確定連絡', 
    
    RATE_TYPE: '契約時給',      
    SENDER: '連絡担当者',       
    METHOD: '連絡方法',        
    STAMP_DATE: '連絡日',      
    STATUS: '対応状況',         
    NO_NEED: '対応不要'         
  }
};

// ==================================================
// 【Triggers】自動編集トリガー・メニュー
// ==================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ 契約管理メニュー')
    .addItem('📝 契約修正エディタを起動', 'showSheetSelector')
    .addSeparator()
    .addItem('✉️ 定期非常勤用の文案を作成', 'showTermSelectionDialog')
    .addItem('🏢 常勤用の文案を作成', 'showJokinDraftDialog') // ★ここをUI呼び出し関数に変更
    .addToUi();
}

/**
 * 編集トリガー (常勤・非常勤 対応版)
 * ・対応不要チェック → 完了＆グレーアウト
 * ・連絡日スタンプ自動入力
 * ・対応状況「完了」 → グレーアウト / 解除 → 色戻し
 */
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  
  // 対象シート判定 (常勤、定期非常勤、テストが含まれるシートのみ動作)
  if (!sheetName.match(/常勤|定期非常勤|テスト/) || range.getRow() < 2) return;

  const colMap = getHeaderMap(sheet); // Draft_Utils.gs (ヘッダー列特定)
  if (!colMap) return;

  const editedCol = range.getColumn();
  const row = range.getRow();

  // --- 機能A: 「対応不要」チェックボックス連動 ---
  if (colMap[CONFIG.HEADERS.NO_NEED] && editedCol === colMap[CONFIG.HEADERS.NO_NEED]) {
    const statusCol = colMap[CONFIG.HEADERS.STATUS];
    if (statusCol) {
      const isChecked = range.isChecked();
      const statusCell = sheet.getRange(row, statusCol);
      const lastCol = sheet.getLastColumn();
      const rowRange = sheet.getRange(row, 1, 1, lastCol);

      if (isChecked) {
        statusCell.setValue("完了");
        rowRange.setBackground("#d9d9d9"); // グレーアウト
        
        // 文案シートから隠す（定期非常勤のみ）
        if (sheetName.includes("定期非常勤")) {
          const name = sheet.getRange(row, colMap[CONFIG.HEADERS.NAME]).getValue();
          try { hideDraftRow(name); } catch(err) { console.log(err); }
        }
        
      } else {
        statusCell.clearContent();
        rowRange.setBackground(null); // 色を戻す
      }
    }
  }

  // --- 機能B: 「送信連絡」変更 → 連絡日スタンプ ---
  if (colMap[CONFIG.HEADERS.SEND_STATUS] && editedCol === colMap[CONFIG.HEADERS.SEND_STATUS]) {
    const stampCol = colMap[CONFIG.HEADERS.STAMP_DATE];
    // 何かしら入力されたら日付を入れる
    if (stampCol && range.getValue()) { 
      sheet.getRange(row, stampCol).setValue(new Date());
    }
  }

  // --- 機能C: 「確定連絡」が「実施済」 → 連絡日スタンプ ---
  if (colMap[CONFIG.HEADERS.CONFIRM_STATUS] && editedCol === colMap[CONFIG.HEADERS.CONFIRM_STATUS]) {
    const stampCol = colMap[CONFIG.HEADERS.STAMP_DATE];
    if (stampCol && range.getValue() === "実施済") { 
      sheet.getRange(row, stampCol).setValue(new Date());
    }
  }

  // --- 機能D: 「対応状況」手動変更 → 色変え ＆ 非表示 ---
  if (colMap[CONFIG.HEADERS.STATUS] && editedCol === colMap[CONFIG.HEADERS.STATUS]) {
    const lastCol = sheet.getLastColumn();
    const rowRange = sheet.getRange(row, 1, 1, lastCol);
    
    // 現在のセルの値を取得（Deleteキーで消した場合なども正確に取得するため getValue を使用）
    const statusVal = range.getValue(); 

    if (statusVal === "完了") {
      // 1. 常勤・非常勤共通：行をグレーアウト
      rowRange.setBackground("#d9d9d9");

      // 2. 定期非常勤のみ：文案行を隠す処理
      if (sheetName.includes("定期非常勤")) {
        const name = sheet.getRange(row, colMap[CONFIG.HEADERS.NAME]).getValue();
        try { hideDraftRow(name); } catch(err) { console.log(err); }
      }
    } else {
      // 3. "完了" 以外（空白や他のステータス）になったら色を元に戻す
      rowRange.setBackground(null);
    }
  }
}

// HTML内でファイルを読み込むための関数
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==================================================
// 【Navigate】画面遷移用関数
// ==================================================

/**
 * UI側の「戻る」ボタンから呼ばれる関数
 * メニューから起動する時と同じ「showSheetSelector」を実行して初期画面に戻す
 */
function loadStartPage() {
  // メニューで定義されている「シート選択画面を表示する関数」を呼び出す
  return showSheetSelector();
}