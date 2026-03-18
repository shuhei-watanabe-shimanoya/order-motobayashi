// メニュー追加
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("カスタムメニュー")
    .addItem("注残を更新", "createPendingOrdersSheetV4")
    .addItem("完了一覧作成＆全同期", "syncCompletedRowsNewFormat")
    .addItem('shopify抽出を実行', 'extractShopifyInventory')    
    .addToUi();
}
