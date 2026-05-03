/**
 * 生育チェック用 巡回帳票自動作成システム（Webアプリ版）
 */

// --- 設定 ---
const FOLDER_ID = "1ShRB0BzAEMQKXMoE6SEWdw8r194zfLkl"; // 共有フォルダのID
const DB_FILE_NAME = "データベース用スプレッドシート";
const MASTER_FILE_NAME = "生育日数マスタ"; 
const OUTPUT_FILE_NAME = "巡回チェック用帳票";

/**
 * Webアプリのエントリーポイント
 */
function doGet(e) {
  const html = HtmlService.createTemplateFromFile('index');
  return html.evaluate()
      .setTitle('生育チェック 巡回帳票作成')
      .setSandboxMode(HtmlService.SandboxMode.IFRAME)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 【機能1】最新のExcelからDBを全件洗い替えで更新する
 */
function updateDatabase() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  
  // 1. 最新の作業実績データ（Excel）を探す
  const dataFiles = folder.searchFiles("title contains '作業実績データ' and mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'");
  if (!dataFiles.hasNext()) {
    return { success: false, message: "作業実績データのExcelファイルが見つかりません。" };
  }
  
  let latestExcel = null;
  let maxDate = new Date(0);
  while(dataFiles.hasNext()){
    const f = dataFiles.next();
    if(f.getLastUpdated() > maxDate){
      maxDate = f.getLastUpdated();
      latestExcel = f;
    }
  }
  
  // 2. DB用スプレッドシートを探す（なければ作成）
  let dbSs;
  const dbFiles = folder.searchFiles("title = '" + DB_FILE_NAME + "' and mimeType = '" + MimeType.GOOGLE_SHEETS + "'");
  if (dbFiles.hasNext()) {
    dbSs = SpreadsheetApp.open(dbFiles.next());
  } else {
    dbSs = SpreadsheetApp.create(DB_FILE_NAME);
    DriveApp.getFileById(dbSs.getId()).moveTo(folder);
  }
  const dbSheet = dbSs.getSheets()[0];
  
  // 3. Excelを一時的にスプレッドシートに変換してデータを取得
  const tempSsId = convertExcelToGoogleSheets(latestExcel.getId(), folder.getId());
  const tempSs = SpreadsheetApp.openById(tempSsId);
  const tempSheet = tempSs.getSheets()[0];
  const rawData = tempSheet.getDataRange().getValues();
  
  // 4. DBに全件洗い替えで書き込み
  dbSheet.clear();
  if (rawData.length > 0) {
    dbSheet.getRange(1, 1, rawData.length, rawData[0].length).setValues(rawData);
  }
  
  // 5. 一時ファイルを削除
  DriveApp.getFileById(tempSsId).setTrashed(true);
  
  return { success: true, message: "データベースを最新のExcelデータで更新しました！（データ元: " + latestExcel.getName() + ")" };
}

/**
 * ExcelをGoogleスプレッドシートに変換（Drive APIが必要）
 */
function convertExcelToGoogleSheets(fileId, folderId) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const config = {
    title: "[一時変換] " + file.getName(),
    parents: [{id: folderId}],
    mimeType: MimeType.GOOGLE_SHEETS
  };
  const result = Drive.Files.insert(config, blob);
  return result.id;
}

/**
 * 【機能2】DBとマスタを読み込み、プレビュー用データを抽出・計算する
 */
function getPreviewData(params) {
  const { lossRate, casePlants, bufferDays } = params;
  const buf = bufferDays !== undefined ? bufferDays : 5;
  
  const folder = DriveApp.getFolderById(FOLDER_ID);
  
  // DBの読み込み
  const dbFiles = folder.searchFiles("title = '" + DB_FILE_NAME + "' and mimeType = '" + MimeType.GOOGLE_SHEETS + "'");
  if (!dbFiles.hasNext()) {
    return { success: false, message: "データベースが見つかりません。先に「DBを更新する」ボタンを押してください。" };
  }
  const dbSs = SpreadsheetApp.open(dbFiles.next());
  const rawData = dbSs.getSheets()[0].getDataRange().getValues();
  
  if (rawData.length < 2) return { success: true, data: [] }; // データなし
  
  // マスタの読み込み
  const masterFiles = folder.searchFiles("title contains '" + MASTER_FILE_NAME + "'");
  let masterData = [];
  if (masterFiles.hasNext()) {
    const mFile = masterFiles.next();
    let mSs;
    let tempId = null;
    
    // もしExcel形式なら一時的にスプレッドシートに変換する
    if (mFile.getMimeType() === MimeType.GOOGLE_SHEETS) {
      mSs = SpreadsheetApp.open(mFile);
    } else {
      tempId = convertExcelToGoogleSheets(mFile.getId(), folder.getId());
      mSs = SpreadsheetApp.openById(tempId);
    }
    
    masterData = mSs.getSheets()[0].getDataRange().getValues().slice(1);
    
    // 一時ファイルを作成した場合は削除
    if (tempId) {
      DriveApp.getFileById(tempId).setTrashed(true);
    }
  }
  
  // 列インデックスの特定
  const headers = rawData[0];
  const colDate = headers.indexOf("日付");
  const colRegion = headers.indexOf("地域名");
  const colField = headers.indexOf("圃場名");
  const colArea = headers.indexOf("圃場面積");
  const colCrop = headers.indexOf("品目名");
  const colVariety = headers.indexOf("品種名");
  const colWork = headers.indexOf("作業名");
  const colAmount = headers.indexOf("定植数量");
  const colRemarks = headers.indexOf("備考"); // なければ-1
  
  const today = new Date();
  today.setHours(0,0,0,0);
  
  // 圃場ごとに最新ステータスを整理
  const fieldStatus = {};
  for (let i = 1; i < rawData.length; i++) {
    const row = rawData[i];
    const fieldName = row[colField];
    const workName = row[colWork];
    if (!fieldName) continue;
    
    // 日付を適切にパース
    let workDateStr = row[colDate];
    let workDate = null;
    if (workDateStr) {
      if (workDateStr instanceof Date) {
        workDate = workDateStr;
      } else {
         workDate = new Date(workDateStr);
      }
    }
    
    if (!fieldStatus[fieldName]) {
      fieldStatus[fieldName] = {
        hasPlanted: false, hasHarvested: false,
        plantDate: null, sowDate: null, plantAmount: 0,
        region: row[colRegion] || "", area: row[colArea] || "",
        crop: row[colCrop] || "", variety: row[colVariety] || "",
        remarks: (colRemarks !== -1 && row[colRemarks]) ? row[colRemarks] : ""
      };
    }
    
    if (workName === "定植") {
      fieldStatus[fieldName].hasPlanted = true;
      fieldStatus[fieldName].plantDate = workDate;
      fieldStatus[fieldName].plantAmount = row[colAmount] || 0;
    } else if (workName === "播種") {
      fieldStatus[fieldName].sowDate = workDate;
    } else if (workName && workName.indexOf("収穫") !== -1) {
      fieldStatus[fieldName].hasHarvested = true;
    }
    
    if (row[colVariety]) fieldStatus[fieldName].variety = row[colVariety];
    if (colRemarks !== -1 && row[colRemarks]) fieldStatus[fieldName].remarks = row[colRemarks];
  }
  
  const previewData = [];
  
  // データの抽出と計算
  for (const fieldName in fieldStatus) {
    const status = fieldStatus[fieldName];
    if (!status.hasPlanted || status.hasHarvested || !status.plantDate) continue;
    
    // 収穫予定日の算出
    let expectedHarvestDate = null;
    const masterDays = findMasterGrowthDays(masterData, status.region, status.crop, status.plantDate);
    if (masterDays > 0) {
      expectedHarvestDate = new Date(status.plantDate);
      expectedHarvestDate.setDate(expectedHarvestDate.getDate() + masterDays);
    } else {
      // マスタがない場合はデフォルト60日
      expectedHarvestDate = new Date(status.plantDate);
      expectedHarvestDate.setDate(expectedHarvestDate.getDate() + 60);
    }
    expectedHarvestDate.setHours(0,0,0,0);
    
    // 【完了判定】収穫予定日から30日経過していたら除外
    const daysSinceExpected = Math.floor((today - expectedHarvestDate) / (1000 * 60 * 60 * 24));
    if (daysSinceExpected >= 30) continue;
    
    // 【タイミング判定】収穫予定日までの日数
    const daysUntilHarvest = Math.floor((expectedHarvestDate - today) / (1000 * 60 * 60 * 24));
    let timingClass = "other"; // その他
    
    // 2週間前（14日前±buf）
    if (daysUntilHarvest >= (14 - buf) && daysUntilHarvest <= (14 + buf)) {
      timingClass = "2weeks";
    }
    // 1週間前（7日前±buf）※重複する期間は1週間前を優先
    if (daysUntilHarvest >= (7 - buf) && daysUntilHarvest <= (7 + buf)) {
      timingClass = "1week";
    }
    
    // 生育日数
    const growthDays = Math.ceil(Math.abs(today - status.plantDate) / (1000 * 60 * 60 * 24));
    
    // 収穫量（ケース換算）
    let expectedAmount = "";
    if (status.plantAmount && lossRate >= 0 && casePlants > 0) {
      const calcAmount = status.plantAmount * (1 - (lossRate / 100)) / casePlants;
      expectedAmount = Math.round(calcAmount);
    }
    
    // 備考欄（「試験」の場合のみ）
    let outputRemarks = "";
    if (status.variety && status.variety.indexOf("試験") !== -1) {
      outputRemarks = status.remarks;
    }
    
    previewData.push({
      region: status.region,
      fieldName: fieldName,
      area: status.area,
      crop: status.crop,
      variety: status.variety,
      remarks: outputRemarks,
      sowDateStr: status.sowDate ? Utilities.formatDate(status.sowDate, Session.getScriptTimeZone(), "yyyy/MM/dd") : "",
      plantDateStr: Utilities.formatDate(status.plantDate, Session.getScriptTimeZone(), "yyyy/MM/dd"),
      plantAmount: status.plantAmount,
      growthDays: growthDays,
      expectedHarvestStr: Utilities.formatDate(expectedHarvestDate, Session.getScriptTimeZone(), "yyyy/MM/dd"),
      expectedHarvestDateValue: expectedHarvestDate.getTime(), // 期間フィルタ用
      expectedAmount: expectedAmount,
      timingClass: timingClass
    });
  }
  
  return { success: true, data: previewData };
}

/**
 * マスタ検索（予定定植日が最も近いレコードの生育日数を取得）
 */
function findMasterGrowthDays(masterData, region, crop, plantDate) {
  let bestMatchDays = 0;
  let minDiff = Infinity;
  const plantTime = plantDate.getTime();
  
  for (let i = 0; i < masterData.length; i++) {
    const mRegion = masterData[i][0];
    const mCrop = masterData[i][1];
    
    // 地域と品目が一致するかチェック
    if (mRegion == region && mCrop == crop) {
      const growthDays = parseInt(masterData[i][3], 10); // D列: 生育日数
      const expectedPlantVal = masterData[i][4];         // E列: 予定定植日
      
      if (!isNaN(growthDays) && expectedPlantVal) {
        let expectedPlantDate;
        // 日付オブジェクトか文字列か判定してDate型に変換
        if (expectedPlantVal instanceof Date) {
          expectedPlantDate = expectedPlantVal;
        } else {
          expectedPlantDate = new Date(expectedPlantVal);
        }
        
        const expectedTime = expectedPlantDate.getTime();
        // 有効な日付であれば、差分を計算して一番近いものを保持
        if (!isNaN(expectedTime)) {
          const diff = Math.abs(plantTime - expectedTime);
          if (diff < minDiff) {
            minDiff = diff;
            bestMatchDays = growthDays;
          }
        }
      }
    }
  }
  return bestMatchDays;
}

/**
 * 【機能3】画面のデータをスプレッドシート（帳票）に出力する
 */
function outputToSheet(dataRows) {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  let ss;
  const files = folder.searchFiles("title = '" + OUTPUT_FILE_NAME + "' and mimeType = '" + MimeType.GOOGLE_SHEETS + "'");
  
  if (files.hasNext()) {
    ss = SpreadsheetApp.open(files.next());
  } else {
    ss = SpreadsheetApp.create(OUTPUT_FILE_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(folder);
  }
  
  const sheet = ss.getSheets()[0];
  sheet.clear();
  
  // ヘッダー作成
  const header = [
    "地域名", "圃場名", "圃場面積", "品目名", "品種名", "備考欄",
    "播種日", "定植日", "定植数量", "生育日数", "収穫予定日", "収穫量"
  ];
  const outputData = [header];
  
  dataRows.forEach(r => {
    outputData.push([
      r.region, r.fieldName, r.area, r.crop, r.variety, r.remarks,
      r.sowDateStr, r.plantDateStr, r.plantAmount, r.growthDays, r.expectedHarvestStr, r.expectedAmount
    ]);
  });
  
  sheet.getRange(1, 1, outputData.length, header.length).setValues(outputData);
  sheet.getRange(1, 1, 1, header.length).setBackground("#d9ead3").setFontWeight("bold");
  sheet.setFrozenRows(1);
  
  return { success: true, url: ss.getUrl() };
}
