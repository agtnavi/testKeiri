function analyzeAllSheetsData() {
  const batchSize = 1000; // 一度に処理する行数（メモリ負荷を軽減するため）
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets(); // すべてのシートを取得

  sheets.forEach(sheet => {
    const sheetName = sheet.getName(); // 現在のシート名を取得

    // シート情報の取得
    const numRows = sheet.getLastRow();     // 最後の行番号（実際のデータがある最終行）
    const numCols = sheet.getLastColumn();  // 最後の列番号（実際のデータがある最終列）
    const totalCells = numRows * numCols;   // セルの総数

    // データタイプのカウント変数
    let textCount = 0;
    let numberCount = 0;
    let blankCount = 0;
    let otherCount = 0;

    // データを分割して分析（バッチ処理）
    for (let startRow = 1; startRow <= numRows; startRow += batchSize) {
      const rowsToFetch = Math.min(batchSize, numRows - startRow + 1);

      // 現在のバッチ範囲のデータを取得
      const data = sheet.getRange(startRow, 1, rowsToFetch, numCols).getValues();

      // データを分析
      data.forEach(row => {
        row.forEach(cell => {
          if (cell === "" || cell === null) {
            blankCount++;
          } else if (typeof cell === "number") {
            numberCount++;
          } else if (typeof cell === "string") {
            textCount++;
          } else {
            otherCount++;
          }
        });
      });

      Logger.log(`シート "${sheetName}" の ${startRow}行目から${startRow + rowsToFetch - 1}行目まで完了`);
    }

    // 各シートの分析結果をログに出力
    Logger.log(`\n--- シート名: ${sheetName} ---`);
    Logger.log(`行数: ${numRows}`);
    Logger.log(`列数: ${numCols}`);
    Logger.log(`セルの総数: ${totalCells}`);
    Logger.log(`テキストセル数: ${textCount}`);
    Logger.log(`数値セル数: ${numberCount}`);
    Logger.log(`空白セル数: ${blankCount}`);
    Logger.log(`その他のセル数: ${otherCount}`);
  });

  Logger.log("すべてのシートの分析が完了しました。");
}
