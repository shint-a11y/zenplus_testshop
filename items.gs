// ---- items.gs ----
// 商品管理API（登録・更新・削除・取得）

// 商品登録シートの列定義（ヘッダー行 = 1行目）
const ITEM_REGISTER_SHEET = '商品登録';
const ITEM_UPDATE_SHEET   = '商品更新';
const ITEM_DELETE_SHEET   = '商品削除';
const ITEM_HEADER_ROW     = 1;
const ITEM_DATA_START_ROW = 2;

// 結果を書き込む列名（シート上のヘッダーと一致させる）
const COL_JOB_ID  = 'job_id（結果）';
const COL_STATUS  = 'ステータス（結果）';

/**
 * 商品登録シートのデータをAPIに送信する
 * POST /public/v1/items
 * 最大1000件ずつバッチ送信
 */
function registerItems() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ITEM_REGISTER_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「商品登録」シートが見つかりません。'); return; }

  const rows = readSheetData(sheet, ITEM_HEADER_ROW, ITEM_DATA_START_ROW);
  if (rows.length === 0) { SpreadsheetApp.getUi().alert('登録するデータがありません。'); return; }

  const payload = rows.map(buildItemPayload).filter(Boolean);
  const chunks = chunkArray(payload, 1000);

  // 結果列のインデックスを取得
  const headers = sheet.getRange(ITEM_HEADER_ROW, 1, 1, sheet.getLastColumn()).getValues()[0];
  const jobIdCol  = headers.indexOf(COL_JOB_ID)  + 1;
  const statusCol = headers.indexOf(COL_STATUS)  + 1;

  let dataRow = ITEM_DATA_START_ROW;
  chunks.forEach((chunk, ci) => {
    const result = callApi('post', '/items', chunk);
    const success = result.status_code === 200;
    const successMsg = 'job_id: ' + result.job_id + '　→ジョブ確認シートに貼り付けて確認';
    const errorMsg   = 'エラー(HTTP ' + (result.status_code || '?') + '): ' + (result.message || JSON.stringify(result));

    appendLog('商品登録', chunk.length, success, success ? successMsg : errorMsg, success ? result.job_id : null);

    // バッチ内の各行に同じjob_idを記録
    chunk.forEach((_, i) => {
      const row = dataRow + i;
      if (jobIdCol > 0 && success) sheet.getRange(row, jobIdCol).setValue(result.job_id);
      if (statusCol > 0) writeResult(sheet, row, statusCol, success, success ? successMsg : errorMsg);
    });
    dataRow += chunk.length;

    if (ci < chunks.length - 1) Utilities.sleep(1100); // レート制限対応
  });

  SpreadsheetApp.getUi().alert('商品登録リクエストを送信しました。\nジョブ確認シートで処理状況を確認してください。');
}

/**
 * 商品更新シートのデータをAPIに送信する
 * PUT /public/v1/items
 */
function updateItems() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ITEM_UPDATE_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「商品更新」シートが見つかりません。'); return; }

  const rows = readSheetData(sheet, ITEM_HEADER_ROW, ITEM_DATA_START_ROW);
  if (rows.length === 0) { SpreadsheetApp.getUi().alert('更新するデータがありません。'); return; }

  const payload = rows.map(row => buildItemPayload(row, true)).filter(Boolean);
  const chunks = chunkArray(payload, 1000);

  const headers = sheet.getRange(ITEM_HEADER_ROW, 1, 1, sheet.getLastColumn()).getValues()[0];
  const jobIdCol  = headers.indexOf(COL_JOB_ID)  + 1;
  const statusCol = headers.indexOf(COL_STATUS)  + 1;

  let dataRow = ITEM_DATA_START_ROW;
  chunks.forEach((chunk, ci) => {
    const result = callApi('put', '/items', chunk);
    const success = result.status_code === 200;
    const successMsg = 'job_id: ' + result.job_id + '　→ジョブ確認シートに貼り付けて確認';
    const errorMsg   = 'エラー(HTTP ' + (result.status_code || '?') + '): ' + (result.message || JSON.stringify(result));

    appendLog('商品更新', chunk.length, success, success ? successMsg : errorMsg, success ? result.job_id : null);

    chunk.forEach((_, i) => {
      const row = dataRow + i;
      if (jobIdCol > 0 && success) sheet.getRange(row, jobIdCol).setValue(result.job_id);
      if (statusCol > 0) writeResult(sheet, row, statusCol, success, success ? successMsg : errorMsg);
    });
    dataRow += chunk.length;

    if (ci < chunks.length - 1) Utilities.sleep(1100);
  });

  SpreadsheetApp.getUi().alert('商品更新リクエストを送信しました。');
}

/**
 * 商品削除シートのデータをAPIに送信する
 * DELETE /public/v1/items
 */
function deleteItems() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ITEM_DELETE_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「商品削除」シートが見つかりません。'); return; }

  const rows = readSheetData(sheet, ITEM_HEADER_ROW, ITEM_DATA_START_ROW);
  if (rows.length === 0) { SpreadsheetApp.getUi().alert('削除するデータがありません。'); return; }

  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert('確認', rows.length + '件の商品を削除します。よろしいですか？', ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  const payload = rows.map(r => ({ item_id: String(r['item_id'] || '').trim() })).filter(r => r.item_id);
  const chunks = chunkArray(payload, 1000);

  const headers = sheet.getRange(ITEM_HEADER_ROW, 1, 1, sheet.getLastColumn()).getValues()[0];
  const jobIdCol  = headers.indexOf(COL_JOB_ID)  + 1;
  const statusCol = headers.indexOf(COL_STATUS)  + 1;

  let dataRow = ITEM_DATA_START_ROW;
  chunks.forEach((chunk, ci) => {
    const result = callApi('delete', '/items', chunk);
    const success = result.status_code === 200;
    const successMsg = 'job_id: ' + result.job_id + '　→ジョブ確認シートに貼り付けて確認';
    const errorMsg   = 'エラー(HTTP ' + (result.status_code || '?') + '): ' + (result.message || JSON.stringify(result));

    appendLog('商品削除', chunk.length, success, success ? successMsg : errorMsg, success ? result.job_id : null);

    chunk.forEach((_, i) => {
      const row = dataRow + i;
      if (jobIdCol > 0 && success) sheet.getRange(row, jobIdCol).setValue(result.job_id);
      if (statusCol > 0) writeResult(sheet, row, statusCol, success, success ? successMsg : errorMsg);
    });
    dataRow += chunk.length;

    if (ci < chunks.length - 1) Utilities.sleep(1100);
  });

  SpreadsheetApp.getUi().alert('商品削除リクエストを送信しました。');
}

/**
 * シート行オブジェクトをAPIペイロードに変換する
 * @param {Object} row          readSheetDataで得た行オブジェクト
 * @param {boolean} isUpdate    trueの場合、空値フィールドをnullとして送る（削除用）
 */
function buildItemPayload(row, isUpdate) {
  const itemId = String(row['item_id'] || '').trim();
  if (!itemId) return null;

  const payload = { item_id: itemId };

  // 文字列フィールド
  ['item_name', 'item_description', 'item_images', 'item_group_id',
   'item_mpn', 'item_brand', 'item_manufacturer', 'item_country',
   'item_specifications', 'item_variation_color', 'item_variation_size',
   'item_variation_3', 'item_variation_4', 'item_variation_5', 'days_to_shipping'].forEach(key => {
    if (row[key] !== undefined && row[key] !== '') {
      payload[key] = String(row[key]);
    } else if (isUpdate && row[key] === '') {
      payload[key] = null;
    }
  });

  // 数値フィールド
  ['item_price', 'item_quantity', 'item_tax_rate', 'item_price_msrp',
   'item_zen_category_id', 'item_barcode', 'item_shipping_size_width',
   'item_shipping_size_height', 'item_shipping_size_length',
   'item_condition', 'domestic_delivery', 'min_quantity', 'max_quantity'].forEach(key => {
    if (row[key] !== undefined && row[key] !== '') {
      const n = Number(row[key]);
      if (!isNaN(n)) payload[key] = n;
    } else if (isUpdate && row[key] === '') {
      payload[key] = null;
    }
  });

  // 浮動小数点フィールド
  if (row['item_shipping_weight'] !== undefined && row['item_shipping_weight'] !== '') {
    const n = parseFloat(row['item_shipping_weight']);
    if (!isNaN(n)) payload['item_shipping_weight'] = n;
  }

  // 真偽値フィールド
  ['item_tax_included', 'item_visibility', 'item_respect_store_delivery_settings'].forEach(key => {
    if (row[key] !== undefined && row[key] !== '') {
      const v = row[key];
      if (v === true || v === 'TRUE' || v === 'true' || v === 1) payload[key] = true;
      else if (v === false || v === 'FALSE' || v === 'false' || v === 0) payload[key] = false;
    }
  });

  // 日付フィールド
  ['sale_start', 'sale_end', 'item_arrival_date'].forEach(key => {
    if (row[key] instanceof Date) {
      payload[key] = Utilities.formatDate(row[key], 'Asia/Tokyo', 'yyyy-MM-dd');
    } else if (row[key] && row[key] !== '') {
      payload[key] = String(row[key]);
    }
  });

  return payload;
}
