/**
 * 在庫抽出：inventory_export系シート → shopify自社出荷在庫(抽出)
 * - A列にシート名を追加
 * - 除外条件：Location(L列) が 'USAmazonFBA倉庫'
 * - 出力列：Sheet Name / SKU / Handle / Title / Available (not editable) / On hand (current)
 */
function extractShopifyInventory() {
  const DEST_SHEET_NAME = 'shopify自社出荷在庫(抽出)';
  const LOCATION_EXCLUDE = 'USAmazonFBA倉庫';

  const REQUIRED_HEADERS = [
    'Sheet Name',
    'SKU',
    'Handle',
    'Title',
    'Available (not editable)',
    'On hand (current)',
  ];

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 出力先シート準備
  let dest = ss.getSheetByName(DEST_SHEET_NAME);
  if (!dest) dest = ss.insertSheet(DEST_SHEET_NAME);
  dest.clearContents();

  // 対象シート収集
  const sourceSheets = ss.getSheets().filter(sh => /inventory_export/i.test(sh.getName()));

  const output = [REQUIRED_HEADERS];

  sourceSheets.forEach(sheet => {
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;

    const header = values[0].map(h => (h || '').toString().trim());

    const idx = {
      Handle: header.indexOf('Handle'),
      Title: header.indexOf('Title'),
      SKU: header.indexOf('SKU'),
      Available: header.indexOf('Available (not editable)'),
      OnHand: header.indexOf('On hand (current)'),
      Location: header.indexOf('Location'),
    };

    if (Object.values(idx).some(i => i < 0)) {
      Logger.log(`シート「${sheet.getName()}」で必要ヘッダー不足`);
      return;
    }

    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const location = (row[idx.Location] || '').toString().trim();
      if (location === LOCATION_EXCLUDE) continue;

      const record = [
        sheet.getName(),                               // Sheet Name
        (row[idx.SKU] || '').toString().trim(),       // SKU
        (row[idx.Handle] || '').toString().trim(),    // Handle
        (row[idx.Title] || '').toString().trim(),     // Title
        row[idx.Available] === '' ? '' : Number(row[idx.Available]),
        row[idx.OnHand] === '' ? '' : Number(row[idx.OnHand]),
      ];

      if (record[1] === '' && record[2] === '') continue; // SKUとHandleが空ならスキップ
      output.push(record);
    }
  });

  // 出力
  if (output.length === 1) {
    dest.getRange(1, 1, 1, REQUIRED_HEADERS.length).setValues([REQUIRED_HEADERS]);
  } else {
    dest.getRange(1, 1, output.length, REQUIRED_HEADERS.length).setValues(output);
  }

  // 整形
  dest.getRange(1, 1, 1, REQUIRED_HEADERS.length).setFontWeight('bold');
  dest.setFrozenRows(1);
  for (let c = 1; c <= REQUIRED_HEADERS.length; c++) dest.autoResizeColumn(c);
  if (dest.getLastRow() >= 2) {
    dest.getRange(2, 5, dest.getLastRow() - 1, 2).setNumberFormat('0'); // 数量列を整数表示
  }
}
