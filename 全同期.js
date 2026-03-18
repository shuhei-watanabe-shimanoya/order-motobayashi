function syncCompletedRowsNewFormat() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName("注残");
  if (!mainSheet) {
    SpreadsheetApp.getUi().alert("「注残」シートが見つかりません。");
    return;
  }

  // ①「注残」シートから「完了」商品だけ抽出（N列＝14列目）
  const data = mainSheet.getDataRange().getValues();
  const headers = data[0];
  const completedRows = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][13] === "完了") {
      completedRows.push(data[i]);
    }
  }

  // ② 完了一覧シート作成
  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "MMdd");
  const completedSheetName = `${today}_完了商品一覧`;
  let completedSheet = ss.getSheetByName(completedSheetName);
  if (completedSheet) ss.deleteSheet(completedSheet);
  completedSheet = ss.insertSheet(completedSheetName);
  completedSheet.appendRow(headers);

  // ③ データ転記。B列のみ数式で書き込み、それ以外は値
  for (let i = 0; i < completedRows.length; i++) {
    const row = completedRows[i];
    const newRow = [];
    for (let col = 0; col < row.length; col++) {
      if (col === 1) {
        // B列だけ数式（C列は3番目なので col=2）
        const formula = `=IFERROR(VLOOKUP(C${i + 2},'商品一覧DB'!$A$1:$D$600,4,FALSE),"")`;
        newRow.push(formula);
      } else {
        newRow.push(row[col]);
      }
    }
    completedSheet.appendRow(newRow);
  }

  // ★B列（商品画像）中央揃え（2行目以降全体に）
  if (completedRows.length > 0) {
    completedSheet.getRange(2, 2, completedRows.length, 1).setHorizontalAlignment("center");
  }

  // ④ 完了リストを元に全シート同期
  const completedItems = completedRows.map(row => ({
    orderDate: row[0],
    jan: row[2],
    quantity: row[3]
  }));

  const sheets = ss.getSheets();
  sheets.forEach(sh => {
    if (sh.getName() === completedSheetName) return;

    const sheetData = sh.getDataRange().getValues();
    for (let i = 1; i < sheetData.length; i++) {
      completedItems.forEach(item => {
        if (
          String(sheetData[i][0]) === String(item.orderDate) &&
          String(sheetData[i][2]) === String(item.jan) &&
          String(sheetData[i][3]) === String(item.quantity)
        ) {
          if (sheetData[i][13] !== "完了") {
            sh.getRange(i + 1, 14).setValue("完了"); // N列
          }
        }
      });
    }
  });

  SpreadsheetApp.getUi().alert("完了商品の抽出・一覧作成・全シート同期が完了しました。");
}
