// ---- setup.gs ----
// 初回セットアップ：全シートとヘッダーを自動作成する

/**
 * 全シートを初期化する（ヘッダー行・サンプルデータ・書式を設定）
 * メニュー「⚙️ シートを初期化する（初回のみ）」から実行
 */
function setupSheets() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'シート初期化',
    '全シートを初期化します。既存のデータは上書きされます。続けますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HEADER_BG  = '#4a86e8';
  const HEADER_FG  = '#ffffff';
  const FILTER_BG  = '#fff2cc';

  // ---- 設定シート ----
  createOrClearSheet(ss, '設定', (sheet) => {
    sheet.getRange('A1').setValue('APIキー').setFontWeight('bold');
    sheet.getRange('B1').setValue('').setBackground('#fce8e6');
    sheet.getRange('A2').setValue('ベースURL').setFontWeight('bold');
    sheet.getRange('B2').setValue('https://api.zenplus.jp/public/v1');
    sheet.getRange('A3').setValue('※ B1にAPIキー（GUID形式）を入力してください').setFontColor('#999999');
    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 400);
  });

  // ---- 商品登録シート ----
  const itemHeaders = [
    'item_id', 'item_name', 'item_description', 'item_images',
    'item_price', 'item_quantity', 'item_condition', 'item_visibility',
    'item_group_id', 'item_variation_color', 'item_variation_size',
    'item_brand', 'item_zen_category_id', 'days_to_shipping',
    COL_JOB_ID, COL_STATUS
  ];
  createOrClearSheet(ss, '商品登録', (sheet) => {
    setHeaderRow(sheet, itemHeaders, HEADER_BG, HEADER_FG);
    // サンプル行
    sheet.getRange(2, 1, 1, 8).setValues([[
      'SAMPLE-001', 'サンプル商品名', '商品説明文をここに記入',
      'https://placehold.jp/500x500.jpg', 1000, 10, 1, true
    ]]);
    sheet.getRange(2, 1, 1, 8).setBackground('#f3f3f3');
    sheet.getRange('A2').setNote('サンプル行です。実際のデータを入力してください。');
    autoResizeColumns(sheet, itemHeaders.length);
  });

  // ---- 商品更新シート ----
  const updateHeaders = [
    'item_id', 'item_name', 'item_description', 'item_images',
    'item_price', 'item_quantity', 'item_condition', 'item_visibility',
    'item_group_id', 'item_variation_color', 'item_variation_size',
    COL_JOB_ID, COL_STATUS
  ];
  createOrClearSheet(ss, '商品更新', (sheet) => {
    setHeaderRow(sheet, updateHeaders, HEADER_BG, HEADER_FG);
    sheet.getRange('A2').setNote('item_idは必須。更新したい列のみ値を入力してください。空欄の列は変更されません。');
    autoResizeColumns(sheet, updateHeaders.length);
  });

  // ---- 商品削除シート ----
  createOrClearSheet(ss, '商品削除', (sheet) => {
    const h = ['item_id', COL_JOB_ID, COL_STATUS];
    setHeaderRow(sheet, h, '#cc0000', HEADER_FG);
    sheet.getRange('A2').setNote('削除したい商品のitem_idを1行に1件入力してください。');
    autoResizeColumns(sheet, h.length);
  });

  // ---- 注文一覧シート ----
  createOrClearSheet(ss, '注文一覧', (sheet) => {
    const filterHeaders = ['status', 'dateFrom', 'dateTo', 'updateDateFrom', 'updateDateTo', 'offset', 'limit'];
    setHeaderRow(sheet, filterHeaders, HEADER_BG, HEADER_FG);
    // フィルター値のデフォルト行
    sheet.getRange(2, 1).setValue(0);
    sheet.getRange(2, 7).setValue(50);
    sheet.getRange(2, 1, 1, filterHeaders.length).setBackground(FILTER_BG);
    sheet.getRange('A1').setNote('status: 0=未発送 1=発送済み 2=お届け済み 6=キャンセル済み');
    sheet.getRange('B1').setNote('dateFrom/dateTo: 例) 2026-03-05T22:06:29+09:00');
    // 3行目以降が結果エリア
    sheet.getRange('A3').setNote('「注文一覧を取得する」を実行するとここに結果が表示されます。');
    autoResizeColumns(sheet, filterHeaders.length);
  });

  // ---- 出荷済み登録シート ----
  createOrClearSheet(ss, '出荷済み登録', (sheet) => {
    const h = ['order_id', 'tracking_code', 'delivery_company', 'despatch_date', '結果'];
    setHeaderRow(sheet, h, '#38761d', HEADER_FG);
    sheet.getRange('D1').setNote('例: 2026-03-15　（空欄の場合は実行日が設定されます）');
    sheet.getRange('C1').setNote('例: ヤマト運輸 / 日本郵便 / 佐川急便');
    autoResizeColumns(sheet, h.length);
  });

  // ---- 注文キャンセルシート ----
  createOrClearSheet(ss, '注文キャンセル', (sheet) => {
    const h = ['order_id', 'cancel_reason', '結果'];
    setHeaderRow(sheet, h, '#cc0000', HEADER_FG);
    sheet.getRange('B1').setNote(
      'キャンセル理由（数値または日本語ラベル）:\n' +
      '1 or 在庫切れ\n2 or 在庫不足\n3 or 価格変更\n' +
      '4 or 送料変更\n5 or 入荷遅れ\n6 or 顧客都合'
    );
    autoResizeColumns(sheet, h.length);
  });

  // ---- ジョブ確認シート ----
  createOrClearSheet(ss, 'ジョブ確認', (sheet) => {
    const h = ['job_id（入力）', 'job_status', '処理総数', '成功数', 'エラー数', 'エラー詳細'];
    setHeaderRow(sheet, h, '#7f6000', HEADER_FG);
    sheet.getRange('A1').setNote('商品登録・更新・削除後に返ったjob_idをA列に入力してください。');
    autoResizeColumns(sheet, h.length);
  });

  // シート順を整理（設定を先頭に）
  orderSheets(ss, ['設定', '商品登録', '商品更新', '商品削除', '注文一覧', '出荷済み登録', '注文キャンセル', 'ジョブ確認']);

  ui.alert('初期化完了！\n設定シートのB1にAPIキーを入力してご利用ください。');
}

// ---- ヘルパー ----

function createOrClearSheet(ss, name, configureFn) {
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    sheet.clearContents();
    sheet.clearFormats();
    sheet.clearNotes();
  } else {
    sheet = ss.insertSheet(name);
  }
  configureFn(sheet);
}

function setHeaderRow(sheet, headers, bgColor, fgColor) {
  const range = sheet.getRange(1, 1, 1, headers.length);
  range.setValues([headers]);
  range.setFontWeight('bold');
  range.setBackground(bgColor);
  range.setFontColor(fgColor);
  sheet.setFrozenRows(1);
}

function autoResizeColumns(sheet, count) {
  for (let i = 1; i <= count; i++) {
    sheet.autoResizeColumn(i);
    // 最低幅を確保
    if (sheet.getColumnWidth(i) < 100) sheet.setColumnWidth(i, 100);
  }
}

function orderSheets(ss, names) {
  names.forEach((name, targetIdx) => {
    const sheet = ss.getSheetByName(name);
    if (sheet) {
      ss.setActiveSheet(sheet);
      ss.moveActiveSheet(targetIdx + 1);
    }
  });
}
