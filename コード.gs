/**
 * 株式会社Circus 情報システム管理
 * エージェントナビ事業：送客管理データ連携スクリプト（分割実行対応版）
 */

function onOpen() {
  SpreadsheetApp.getActiveSpreadsheet()
    .addMenu('手動実行', [
      { name: '実行', functionName: 'start_transferData' }, // 呼び出し関数名を変更
      { name: '処理中断・リセット', functionName: 'reset_script' } // 緊急停止用
    ]);
}

// 初回起動用のラッパー関数
function start_transferData() {
  // 以前のプロパティやトリガーが残っていたら削除してクリーンな状態で開始
  reset_script();
  main_transferData();
}

// 実処理関数（トリガーからも呼ばれる）
function main_transferData() {
  var startTime = Date.now(); // 開始時刻
  var MAX_EXECUTION_TIME = 280 * 1000; // 制限時間 (280秒 = 4分40秒。6分の壁に対し余裕を持つ)
  
  var scriptProps = PropertiesService.getScriptProperties();
  
  // --- 1. 設定情報の定義 ---
  var NEW_SS_ID = "1yS4ua89_AxOgLh0Sf6rf8r1KxHPLXaty599ypzn3eBE";
  var SOURCE_SHEET_NAME = "送客管理";
  var TARGET_SHEET_NAME = "参照用(送客済み管理)";
  
  // --- 2. シートの取得 ---
  var sourceSS = SpreadsheetApp.openById(NEW_SS_ID);
  var fromSheet = sourceSS.getSheetByName(SOURCE_SHEET_NAME);
  var toSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TARGET_SHEET_NAME);

  if (!fromSheet || !toSheet) {
    Browser.msgBox("エラー: シートが見つかりません。");
    return;
  }

  // --- 3. データの取得と初期化判定 ---
  // 保存された進捗状況を取得（なければ 0）
  var savedIndex = parseInt(scriptProps.getProperty('PROCESSED_INDEX') || '0');
  
  // 初回実行時のみシートをクリア
  if (savedIndex === 0) {
    console.log("【開始】新規実行：シートをクリアします。");
    toSheet.clear();
    SpreadsheetApp.flush();
  } else {
    console.log("【再開】" + savedIndex + " 行目から処理を再開します。");
  }

  // ソースデータの全量取得
  // ※数万行の場合、ここだけで時間がかかる場合は「必要な列だけ取得」などの工夫が必要ですが一旦維持
  var lastRow = fromSheet.getLastRow();
  var lastCol = fromSheet.getLastColumn();
  
  if (lastRow < 1) return;

  // 全データを取得 (メモリ不足になる場合は範囲指定で分割取得が必要ですが、数万行なら通常は耐えられます)
  var sourceData = fromSheet.getRange(1, 1, lastRow, lastCol).getValues();
  var totalRows = sourceData.length;

  // --- 4. バッチ処理ループ ---
  var BATCH_SIZE = 2000; // 1回に処理・書き込む行数
  var currentDataBatch = [];
  
  // savedIndex からループ開始
  for (var i = savedIndex; i < totalRows; i++) {
    
    // ■ タイムアウト監視と中断処理 ■
    // 現在時刻 - 開始時刻 > 制限時間 なら中断
    if (Date.now() - startTime > MAX_EXECUTION_TIME) {
      // 現在のバッチを書き込んでから中断
      if (currentDataBatch.length > 0) {
        writeBatch(toSheet, currentDataBatch, i - currentDataBatch.length);
      }
      
      // 次回の開始位置を保存
      scriptProps.setProperty('PROCESSED_INDEX', i.toString());
      
      // 次回のトリガーを設定（1分後に再実行）
      ScriptApp.newTrigger('main_transferData')
        .timeBased()
        .after(60 * 1000)
        .create();
        
      console.log("【中断】時間制限に達しました。次回開始位置: " + i + "。1分後に再開します。");
      SpreadsheetApp.getActiveSpreadsheet().toast("処理を中断し、1分後に自動再開します (" + i + "/" + totalRows + ")");
      return; // 処理終了
    }

    // --- 行ごとのマッピング処理 (元のロジック) ---
    var row = sourceData[i];
    var newRow = new Array(99).fill(""); 
    var rowNum = i + 1; // 実際の行番号

    // A列
    newRow[0] = row[64] || "";
    // B列
    newRow[1] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:F, 4, 0)";
    // C列
    newRow[2] = '=TEXT(VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:D, 2, 0), \"yyyy年MM月\")";
    // E列
    newRow[4] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:G, 5, 0)";
    // F, G列
    newRow[5] = row[2];
    newRow[6] = row[3];
    // M列
    newRow[12] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:N, 12, 0)";
    // AO-AR列
    newRow[40] = row[6];
    newRow[41] = row[5];
    newRow[42] = row[7];
    newRow[43] = row[8];
    
    // AS列条件分岐
    if (row[1] != "面談実施") {
      newRow[44] = row[1];
    } else {
      newRow[44] = row[9];
    }

    // AT〜CU列コピー
    for (var k = 0; k <= (63 - 10); k++) {
      var sourceVal = row[10 + k];
      if ((45 + k) === 49) { // AX列
        if (sourceVal === '済') newRow[45 + k] = true;
        else if (sourceVal === '未') newRow[45 + k] = false;
        else newRow[45 + k] = sourceVal; 
      } else {
        newRow[45 + k] = sourceVal;
      }
    }

    // バッチに追加
    currentDataBatch.push(newRow);

    // バッチサイズに達したら書き込み
    if (currentDataBatch.length >= BATCH_SIZE) {
      writeBatch(toSheet, currentDataBatch, i - BATCH_SIZE + 1);
      currentDataBatch = []; // バッチクリア
    }
  }

  // --- 5. ループ終了後の残データ書き込み ---
  if (currentDataBatch.length > 0) {
    writeBatch(toSheet, currentDataBatch, totalRows - currentDataBatch.length);
  }

  // --- 6. 完了処理 ---
  reset_script(); // プロパティとトリガーのお掃除
  
  var time = Utilities.formatDate(new Date(), "JST", "MM/dd HH:mm");
  console.log("【完了】全データ転記完了: " + time);
  SpreadsheetApp.getActiveSpreadsheet().toast("全データの転記が完了しました: " + time);
}

// データの書き込み用サブ関数
function writeBatch(sheet, data, startIndex) {
  if (data.length === 0) return;
  // 書き込み開始行 = 以前の行数 + 1 (startIndexは0始まりのindexなので +1 で行番号)
  // ただし、今回は i が全データのインデックスなので、
  // 書き込む場所は「シートの最終行の次」ではなく、計算上の位置を指定する方が安全
  // （再開時に appendRow だとズレる可能性があるため）
  
  // シートの1行目から書き込むため、行番号 = startIndex + 1
  sheet.getRange(startIndex + 1, 1, data.length, data[0].length).setValues(data);
  SpreadsheetApp.flush(); // 即時反映
  console.log("書き込み完了: " + (startIndex + data.length) + " 行目まで");
}

// プロパティとトリガーをリセットする関数
function reset_script() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('PROCESSED_INDEX');
  
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'main_transferData') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}