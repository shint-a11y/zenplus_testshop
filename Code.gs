// ---- Code.gs ----
// エントリーポイント：カスタムメニューの定義

/**
 * スプレッドシートを開いたときにカスタムメニューを追加する
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛒 ZenMarket操作')
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu('📦 商品管理')
        .addItem('商品を登録する',    'registerItems')
        .addItem('商品を更新する',    'updateItems')
        .addItem('商品を削除する',    'deleteItems')
    )
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu('📋 注文管理')
        .addItem('注文一覧を取得する',    'getOrders')
        .addItem('出荷済みに登録する',    'markAsShipped')
        .addItem('注文をキャンセルする',  'cancelOrders')
    )
    .addItem('🔍 ジョブ状況を確認する', 'checkJobStatus')
    .addSeparator()
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu('📝 操作ログ')
        .addItem('操作ログを表示する',   'showLog')
        .addItem('操作ログを削除する',   'clearLog')
    )
    .addSeparator()
    .addItem('⚙️ シートを初期化する（初回のみ）', 'setupSheets')
    .addToUi();
}
