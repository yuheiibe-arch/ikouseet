function debugAllLocationsExactAndFullTime() {
  Logger.log("=== 全拠点・全時間帯の時給取得テストを開始します ===");

  const MASTER_URL = 'https://docs.google.com/spreadsheets/d/1eqejNaKWSuHVnRwxaGT-RHgOnlsHkcXYQ5J32B8T_XM/edit';
  let masterSs;
  try {
    masterSs = SpreadsheetApp.openByUrl(MASTER_URL);
  } catch(e) {
    Logger.log("❌ スプレッドシートが開けません。");
    return;
  }

  const sheet2025 = masterSs.getSheetByName('2025年度（年間）');
  const sheet2026 = masterSs.getSheetByName('2026年度（上期）');
  const masterMap = fetchMasterData().map;

  // 【2025年度】全時間帯をマップに格納
  const map2025 = {};
  if (sheet2025) {
    const values2025 = sheet2025.getRange('B2:O' + Math.max(2, sheet2025.getLastRow())).getValues();
    values2025.forEach(row => {
      const clinic = (row[0] || '').toString().trim();
      const department = (row[1] || '').toString().replace(/\s+/g, '');
      if (clinic) {
        map2025[`${clinic}||${department}`] = { 
          wd_am: row[3], wd_pm: row[4], wd_nt: row[5],   // 平日 午前/午後/夜間
          hol_am: row[11], hol_pm: row[12], hol_nt: row[13] // 日祝 午前/午後/夜間
        };
      }
    });
  }

  // 【2026年度】データ配列取得
  let data2026 = [];
  if (sheet2026) {
    data2026 = sheet2026.getDataRange().getValues();
  }

  // ★2025年用検索関数
  function findRate2025(formalName, deptName) {
    const exact = map2025[`${formalName}||${deptName}`] || map2025[`${formalName}||共通`] || map2025[`${formalName}||`];
    if (exact) return exact;

    for (const key in map2025) {
      const parts = key.split("||");
      const c = parts[0], d = parts[1];
      if (c.includes(formalName) || formalName.includes(c)) {
        if (deptName === "小児科" && (d.includes("小児") || c.includes("小児"))) return map2025[key];
        if (deptName === "内科" && (!d.includes("小児") && !c.includes("小児"))) return map2025[key];
      }
    }
    return null;
  }

  const locations = [
    "西葛西", "北葛西", "代官山", "亀有", "柏の葉", "錦糸町", "武蔵小杉", "東品川", 
    "志木", "越谷レイクタウン", "武蔵小山", "光が丘", "板橋", "川口", "流山おおたかの森", 
    "八千代緑が丘", "南浦和", "西新井", "天王町", "草加松原", "東雲", "海老名", 
    "茅ヶ崎", "千葉ニュータウン中央", "小田栄", "川越", "新鎌ケ谷", "国立", "稲毛海岸", 
    "所沢", "東戸塚", "東岸和田", "相模原", "高田", "阿波座", "村上", "天美", 
    "新百合ヶ丘", "堺鉄砲町", "長吉長原", "北綾瀬", "与野", "鶴見緑地", "豊中", 
    "武蔵境", "用賀", "今里", "千里丘", "相模大野", "二和向台"
  ];

  locations.forEach(loc => {
    Logger.log(`\n🏥 拠点: ${loc}`);
    const cleanLoc = normalizeLocationName(loc);
    const formalName = masterMap[cleanLoc] || cleanLoc;

    // ★指定の拠点のみ内科を含め、それ以外は小児科のみ設定
    const targetDepts = (loc === "北葛西" || loc === "亀有") ? ["内科", "小児科"] : ["小児科"];

    targetDepts.forEach(dept => {
      Logger.log(`  ▼ ${dept}`);
      
      // --- 2025年の出力 ---
      const r25 = findRate2025(formalName, dept);
      if (r25) {
        Logger.log(`    ✅ 2025年: [平日] 午前 ${r25.wd_am}円 / 午後 ${r25.wd_pm}円 / 夜間 ${r25.wd_nt}円`);
        Logger.log(`               [日祝] 午前 ${r25.hol_am}円 / 午後 ${r25.hol_pm}円 / 夜間 ${r25.hol_nt}円`);
      } else {
        Logger.log(`    ❌ 2025年: データなし`);
      }

      // --- 2026年の出力 ---
      const r26 = getRate(data2026, formalName, dept, masterMap);
      if (r26) {
        Logger.log(`    ✅ 2026年: [平日] 午前 ${r26[3]}円 / 午後 ${r26[4]}円 / 夜間 ${r26[5]}円`);
        Logger.log(`               [休日] 午前 ${r26[6]}円 / 午後 ${r26[7]}円 / 夜間 ${r26[8]}円`);
      } else {
        Logger.log(`    ❌ 2026年: データなし`);
      }
    });
  });

  Logger.log("\n=== テスト完了 ===");
}