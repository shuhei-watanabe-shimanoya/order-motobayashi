function createPendingOrdersSheetV4() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  const targetSheetName = "注残";

  // ヘッダー
  const headers = [
    "発注日", "商品画像", "JANコード", "発注合計", "US", "DE", "UK", "SH・自社",
    "メーカー名", "商品名", "定価", "コスト\n税抜", "ASIN", "入荷完了",
    "JAN②", "SKU", "備考(入荷時期など)", "注残合計数", "廃盤情報"
  ];

  // 注残シートをクリアまたは新規作成
  let targetSheet = spreadsheet.getSheetByName(targetSheetName);
  if (!targetSheet) {
    targetSheet = spreadsheet.insertSheet(targetSheetName);
  } else {
    targetSheet.clear();
  }
  targetSheet.appendRow(headers);

  const uniqueKeys = new Set();
  const outRows = []; // 出力値本体

  sheets.forEach(sheet => {
    if (sheet.getName() === targetSheetName) return;

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;
    const headerRow = values[0];

    const colIndex = {
      発注日: headerRow.indexOf("発注日"),
      商品画像: headerRow.indexOf("商品画像"),
      JANコード: headerRow.indexOf("JANコード"),
      発注合計: headerRow.indexOf("発注合計"),
      US: headerRow.indexOf("US"),
      DE: headerRow.indexOf("DE"),
      UK: headerRow.indexOf("UK"),
      SH自社: headerRow.indexOf("SH・自社"),
      メーカー名: headerRow.indexOf("メーカー名"),
      商品名: headerRow.indexOf("商品名"),
      定価: headerRow.indexOf("定価"),
      コスト税抜: headerRow.indexOf("コスト\n税抜"),
      ASIN: headerRow.indexOf("ASIN"),
      入荷完了: headerRow.indexOf("入荷完了"),
      JAN2: headerRow.indexOf("JAN②"),
      SKU: headerRow.indexOf("SKU"),
      備考: headerRow.indexOf("備考(入荷時期など)"),
      注残合計数: headerRow.indexOf("注残合計数"),
      廃盤情報: headerRow.indexOf("廃盤情報"),
    };

    if (colIndex.発注日 < 0 || colIndex.JANコード < 0 || colIndex.入荷完了 < 0) return;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const 発注日 = row[colIndex.発注日];
      const JANコード = row[colIndex.JANコード];
      const 入荷完了 = row[colIndex.入荷完了];

      if (
        発注日 &&
        JANコード &&
        入荷完了 === "未"
      ) {
        const key = `${発注日}_${JANコード}`;
        if (uniqueKeys.has(key)) continue;
        uniqueKeys.add(key);

        outRows.push([
          row[colIndex.発注日], "", row[colIndex.JANコード], row[colIndex.発注合計],
          row[colIndex.US], row[colIndex.DE], row[colIndex.UK], row[colIndex.SH自社],
          row[colIndex.メーカー名], row[colIndex.商品名], row[colIndex.定価], row[colIndex.コスト税抜],
          row[colIndex.ASIN], row[colIndex.入荷完了], row[colIndex.JAN2], row[colIndex.SKU],
          row[colIndex.備考], row[colIndex.注残合計数], row[colIndex.廃盤情報]
        ]);
      }
    }
  });

  // まとめて書き込み
  if (outRows.length > 0) {
    targetSheet.getRange(2, 1, outRows.length, headers.length).setValues(outRows);

    // B列に数式をまとめてセット
    const formulas = outRows.map((_, idx) => [
      `=IFERROR(VLOOKUP(C${idx + 2},'商品一覧DB'!$A$1:$D$600,4,FALSE),"")`
    ]);
    targetSheet.getRange(2, 2, formulas.length, 1).setFormulas(formulas);

    // B列中央揃え
    targetSheet.getRange(2, 2, formulas.length, 1).setHorizontalAlignment("center");

    // ここからバリデーション追加部分 ====
    // N列（13列目）、2行目～データ最終行
    const validationRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["未", "完了"], true)
      .setAllowInvalid(false)
      .build();
    targetSheet.getRange(2, 14, outRows.length, 1).setDataValidation(validationRule);
    // ==== ここまで ====
  }

  SpreadsheetApp.flush();
}
