/**
 * 顧客情報集約スプレッドシート移管用：IMPORTRANGE一括設定スクリプト
 * シート名「参照用(求職者管理)」に対して、指定された各列・各行に数式を代入します。
 */
function setTransferFormulas() {
  // ---------------------------------------------------------
  // 1. 設定情報
  // ---------------------------------------------------------
  const SOURCE_SS_ID = "1yS4ua89_AxOgLh0Sf6rf8r1KxHPLXaty599ypzn3eBE"; // 参照元のID
  const SOURCE_SHEET_NAME = "求職者管理"; // 参照元のシート名
  const TARGET_SHEET_NAME = "参照用(求職者管理)"; // 書き込み先のシート名

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TARGET_SHEET_NAME);

  // シートが存在しない場合はエラーを表示して終了
  if (!sheet) {
    SpreadsheetApp.getUi().alert("エラー: 「" + TARGET_SHEET_NAME + "」というシートが見つかりません。");
    return;
  }

  // 分割する行の定義 (開始行と終了行のセット)
  const rowConfig = [
    { start: 1,     end: 4000 },
    { start: 4001,  end: 8000 },
    { start: 8001,  end: 12000 },
    { start: 12001, end: 16000 },
    { start: 16001, end: 20000 },
    { start: 20001, end: 24000 },
    { start: 24001, end: 28000 }

  ];

  // ---------------------------------------------------------
  // 2. A列の処理 (参照先：A) 【追加】
  // ---------------------------------------------------------
  rowConfig.forEach(function(range) {
    // 数式の組み立て
    var sourceRange = SOURCE_SHEET_NAME + "!A" + range.start + ":B" + range.end;
    var formula = '=IMPORTRANGE("' + SOURCE_SS_ID + '", "' + sourceRange + '")';
    
    // 指定した行（A1, A4001...）に数式を入力
    sheet.getRange("A" + range.start).setFormula(formula);
  });

  // ---------------------------------------------------------
  // 3. C列の処理 (ARRAYFORMULA) 【追加】
  // ---------------------------------------------------------
  // C列にデータが残っているとARRAYFORMULAがエラーになるため、C列を一旦クリアします
  sheet.getRange("C:C").clearContent();
  // C1セルに数式を設定
  sheet.getRange("C1").setFormula('=ARRAYFORMULA(A1:A)');


  // ---------------------------------------------------------
  // 4. D列の処理 (参照先：D)
  // ---------------------------------------------------------
  rowConfig.forEach(function(range) {
    var sourceRange = SOURCE_SHEET_NAME + "!D" + range.start + ":D" + range.end;
    var formula = '=IMPORTRANGE("' + SOURCE_SS_ID + '", "' + sourceRange + '")';
    sheet.getRange("D" + range.start).setFormula(formula);
  });

  // ---------------------------------------------------------
  // 5. F列の処理 (参照先：F〜P)
  // ---------------------------------------------------------
  rowConfig.forEach(function(range) {
    var sourceRange = SOURCE_SHEET_NAME + "!F" + range.start + ":P" + range.end;
    var formula = '=IMPORTRANGE("' + SOURCE_SS_ID + '", "' + sourceRange + '")';
    sheet.getRange("F" + range.start).setFormula(formula);
  });

  // ---------------------------------------------------------
  // 6. S列の処理 (参照先：Q〜AV)
  // ---------------------------------------------------------
  rowConfig.forEach(function(range) {
    var sourceRange = SOURCE_SHEET_NAME + "!Q" + range.start + ":AV" + range.end;
    var formula = '=IMPORTRANGE("' + SOURCE_SS_ID + '", "' + sourceRange + '")';
    sheet.getRange("S" + range.start).setFormula(formula);
  });

  // ---------------------------------------------------------
  // 7. 完了通知
  // ---------------------------------------------------------
  SpreadsheetApp.getUi().alert("A列・C列・D列・F列・S列の数式設定が完了しました。");
}

//ーーーー
function replaceFormulasSimply() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 置換したいパターンのリスト
  // 【左】検索する文字列  → 【右】置換後の文字列
  const targets = [
    // T列のパターン
    { from: "'参照用(求職者管理)'!$T:$T,true",     to: "'参照用(求職者管理)'!$T:$T,\"済\"" },
    { from: "'参照用(求職者管理)'!$T:$T,\"TRUE\"", to: "'参照用(求職者管理)'!$T:$T,\"済\"" },
    { from: "'参照用(求職者管理)'!$T:$T,'TRUE'",   to: "'参照用(求職者管理)'!$T:$T,\"済\"" },
    { from: "'参照用(求職者管理)'!$T:$T,\"true\"", to: "'参照用(求職者管理)'!$T:$T,\"済\"" },
    { from: "'参照用(求職者管理)'!$T:$T,'true'",   to: "'参照用(求職者管理)'!$T:$T,\"済\"" },

    // Y列のパターン
    { from: "'参照用(求職者管理)'!$Y:$Y,true",     to: "'参照用(求職者管理)'!$Y:$Y,\"済\"" },
    { from: "'参照用(求職者管理)'!$Y:$Y,\"TRUE\"", to: "'参照用(求職者管理)'!$Y:$Y,\"済\"" },
    { from: "'参照用(求職者管理)'!$Y:$Y,'TRUE'",   to: "'参照用(求職者管理)'!$Y:$Y,\"済\"" },
    { from: "'参照用(求職者管理)'!$Y:$Y,\"true\"", to: "'参照用(求職者管理)'!$Y:$Y,\"済\"" },
    { from: "'参照用(求職者管理)'!$Y:$Y,'true'",   to: "'参照用(求職者管理)'!$Y:$Y,\"済\"" },

    // AE列のパターン
    { from: "'参照用(求職者管理)'!$AE:$AE,true",     to: "'参照用(求職者管理)'!$AE:$AE,\"済\"" },
    { from: "'参照用(求職者管理)'!$AE:$AE,\"TRUE\"", to: "'参照用(求職者管理)'!$AE:$AE,\"済\"" },
    { from: "'参照用(求職者管理)'!$AE:$AE,'TRUE'",   to: "'参照用(求職者管理)'!$AE:$AE,\"済\"" },
    { from: "'参照用(求職者管理)'!$AE:$AE,\"true\"", to: "'参照用(求職者管理)'!$AE:$AE,\"済\"" },
    { from: "'参照用(求職者管理)'!$AE:$AE,'true'",   to: "'参照用(求職者管理)'!$AE:$AE,\"済\"" }
  ];

  // リストを順番に実行
  targets.forEach(function(item) {
    // スプレッドシート全体を一括置換
    ss.createTextFinder(item.from)
      .matchFormulaText(true)  // ★ここが重要：数式の中身も検索対象にするオプション
      .replaceAllWith(item.to);
  });

  Browser.msgBox("完了しました。");
}