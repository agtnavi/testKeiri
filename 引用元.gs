function findUniqueSheetFunctionsWithReferences() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = spreadsheet.getSheets();
  var result = [];
  
  sheets.forEach(function(sheet) {
    var sheetName = sheet.getName();
    var dataRange = sheet.getDataRange();
    var formulas = dataRange.getFormulas(); // すべてのセルの数式を取得

    var uniqueFunctions = new Set(); // シート内で一意な関数を保存
    var referencedSheets = new Set(); // シート内で一意な引用元を保存

    for (var row = 0; row < formulas.length; row++) {
      for (var col = 0; col < formulas[row].length; col++) {
        var formula = formulas[row][col];
        if (formula) {
          // 使用関数を抽出 (一意に保存)
          var functionPattern = /([A-Z]+)\(/g; // すべての関数を抽出
          var match;
          while ((match = functionPattern.exec(formula)) !== null) {
            var functionName = match[1].toUpperCase();
            uniqueFunctions.add(functionName);
          }
          
          // 引用元シートを抽出 (一意に保存)
          var sheetRefPattern = /(?:'([^']+)'|([a-zA-Z0-9_]+))!/g;
          while ((match = sheetRefPattern.exec(formula)) !== null) {
            var refSheet = match[1] || match[2];
            if (refSheet && refSheet !== sheetName) {
              referencedSheets.add(refSheet);
            }
          }
          
          // IMPORTRANGE 用の外部スプレッドシートID/URL 抽出
          if (formula.startsWith('=IMPORTRANGE(')) {
            var importrangeMatch = formula.match(/=IMPORTRANGE\("([^"]+)"/);
            if (importrangeMatch) {
              referencedSheets.add(importrangeMatch[1]);
            }
          }
        }
      }
    }

    // シートごとの一意な関数と引用元シートを記録
    result.push([
      sheetName, 
      Array.from(uniqueFunctions).sort().join(', ') || '(なし)', 
      Array.from(referencedSheets).sort().join(', ') || '(なし)'
    ]);
  });

  // 結果をシートに出力
  if (result.length > 0) {
    var resultSheet = spreadsheet.getSheetByName('シート関数と引用元一覧') || spreadsheet.insertSheet('シート関数と引用元一覧');
    resultSheet.clear(); // シートを初期化
    resultSheet.appendRow(['シート名', '使用関数 (一意)', '引用元シート/URL (一意)']);
    result.forEach(function(row) {
      resultSheet.appendRow(row);
    });
    SpreadsheetApp.flush();
    Logger.log('シート関数と引用元一覧シートに結果を出力しました。');
  } else {
    Logger.log('関数や引用元が使用されているシートは見つかりませんでした。');
  }
}
