/**
 * 株式会社Circus 情報システム管理
 * エージェントナビ事業：送客管理データ連携スクリプト（分割実行対応版・排他制御付き）
 */

function onOpen() {
  SpreadsheetApp.getActiveSpreadsheet()
    .addMenu('手動実行', [
      { name: '実行', functionName: 'start_transferData' },
      { name: '処理中断・リセット', functionName: 'reset_script' }
    ]);
}

// 初回起動用のラッパー関数
function start_transferData() {
  reset_script();
  main_transferData();
}

// 実処理関数（トリガーからも呼ばれる）
function main_transferData() {
  // ■ 修正点1：ロックを取得（二重起動防止） ■
  // 既に誰かが実行中なら、ロックが取れずにエラーになるか待たされる。
  // ここでは「0ミリ秒待機」＝即座に諦める設定にして、重複実行を完全に防ぎます。
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(0)) { 
    console.log("【スキップ】他のプロセスが実行中のため、この実行をスキップしました。");
    return; // 重複起動なので何もしないで終了
  }

  try {
    // --- ここから既存の処理 ---
    var startTime = Date.now();
    var MAX_EXECUTION_TIME = 280 * 1000;
    
    var scriptProps = PropertiesService.getScriptProperties();
    
    var NEW_SS_ID = "1yS4ua89_AxOgLh0Sf6rf8r1KxHPLXaty599ypzn3eBE";
    var SOURCE_SHEET_NAME = "送客管理";
    var TARGET_SHEET_NAME = "参照用(送客済み管理)";
    
    var sourceSS = SpreadsheetApp.openById(NEW_SS_ID);
    var fromSheet = sourceSS.getSheetByName(SOURCE_SHEET_NAME);
    var toSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TARGET_SHEET_NAME);

    if (!fromSheet || !toSheet) {
      Browser.msgBox("エラー: シートが見つかりません。");
      return;
    }

    var savedIndex = parseInt(scriptProps.getProperty('PROCESSED_INDEX') || '0');
    
    if (savedIndex === 0) {
      console.log("【開始】新規実行：シートをクリアします。");
      toSheet.clear();
      SpreadsheetApp.flush();
    } else {
      console.log("【再開】" + savedIndex + " 行目から処理を再開します。");
    }

    var lastRow = fromSheet.getLastRow();
    var lastCol = fromSheet.getLastColumn();
    
    if (lastRow < 1) return;

    var sourceData = fromSheet.getRange(1, 1, lastRow, lastCol).getValues();
    var totalRows = sourceData.length;

    var BATCH_SIZE = 2000;
    var currentDataBatch = [];
    
    for (var i = savedIndex; i < totalRows; i++) {
      
      if (Date.now() - startTime > MAX_EXECUTION_TIME) {
        if (currentDataBatch.length > 0) {
          writeBatch(toSheet, currentDataBatch, i - currentDataBatch.length);
        }
        
        scriptProps.setProperty('PROCESSED_INDEX', i.toString());
        
        // トリガー作成前に、既存の同名トリガーが無いか念のため確認・削除しても良いが
        // ロック機構があれば、多少トリガーが重複しても実行されないので安全です。
        ScriptApp.newTrigger('main_transferData')
          .timeBased()
          .after(60 * 1000)
          .create();
          
        console.log("【中断】時間制限に達しました。次回開始位置: " + i + "。1分後に再開します。");
        SpreadsheetApp.getActiveSpreadsheet().toast("処理を中断し、1分後に自動再開します (" + i + "/" + totalRows + ")");
        return; 
      }

      var row = sourceData[i];
      var newRow = new Array(99).fill(""); 
      var rowNum = i + 1; 

      newRow[0] = row[64] || "";
      newRow[1] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:F, 4, 0)";
      newRow[2] = '=TEXT(VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:D, 2, 0), \"yyyy年MM月\")";
      newRow[4] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:G, 5, 0)";
      newRow[5] = row[2];
      newRow[6] = row[3];
      newRow[12] = '=VLOOKUP(F' + rowNum + ", '参照用(求職者管理)'!C:N, 12, 0)";
      newRow[40] = row[6];
      newRow[41] = row[5];
      newRow[42] = row[7];
      newRow[43] = row[8];
      
      if (row[1] != "面談実施") {
        newRow[44] = row[1];
      } else {
        newRow[44] = row[9];
      }

      for (var k = 0; k <= (63 - 10); k++) {
        var sourceVal = row[10 + k];
        if ((45 + k) === 49) {
          if (sourceVal === '済') newRow[45 + k] = true;
          else if (sourceVal === '未') newRow[45 + k] = false;
          else newRow[45 + k] = sourceVal; 
        } else {
          newRow[45 + k] = sourceVal;
        }
      }

      currentDataBatch.push(newRow);

      if (currentDataBatch.length >= BATCH_SIZE) {
        writeBatch(toSheet, currentDataBatch, i - BATCH_SIZE + 1);
        currentDataBatch = []; 
      }
    }

    if (currentDataBatch.length > 0) {
      writeBatch(toSheet, currentDataBatch, totalRows - currentDataBatch.length);
    }

    reset_script(); 
    
    var time = Utilities.formatDate(new Date(), "JST", "MM/dd HH:mm");
    console.log("【完了】全データ転記完了: " + time);
    SpreadsheetApp.getActiveSpreadsheet().toast("全データの転記が完了しました: " + time);

  } catch (e) {
    console.error("エラー発生: " + e);
    throw e;
  } finally {
    // ■ 修正点2：処理終了時に必ずロックを解除 ■
    lock.releaseLock();
  }
}

function writeBatch(sheet, data, startIndex) {
  if (data.length === 0) return;
  sheet.getRange(startIndex + 1, 1, data.length, data[0].length).setValues(data);
  SpreadsheetApp.flush();
  console.log("書き込み完了: " + (startIndex + data.length) + " 行目まで");
}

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