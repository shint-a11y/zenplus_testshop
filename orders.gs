// ---- orders.gs ----
// 注文管理API（一覧取得・出荷済み登録・キャンセル）

const ORDER_LIST_SHEET   = '注文一覧';
const ORDER_SHIP_SHEET   = '出荷済み登録';
const ORDER_CANCEL_SHEET = '注文キャンセル';

/**
 * 注文一覧を取得してシートに書き込む
 * GET /public/v1/orders
 * フィルター行（2行目）の値を参照する
 */
function getOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ORDER_LIST_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「注文一覧」シートが見つかりません。'); return; }

  // 2行目からフィルター値を読み取る（ヘッダーは1行目）
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const filterRow = sheet.getRange(2, 1, 1, headers.length).getValues()[0];
  const filterMap = {};
  headers.forEach((h, i) => { if (h) filterMap[h] = filterRow[i]; });

  const params = {
    status:         filterMap['status']         !== '' ? filterMap['status']         : undefined,
    dateFrom:       filterMap['dateFrom']        !== '' ? filterMap['dateFrom']        : undefined,
    dateTo:         filterMap['dateTo']          !== '' ? filterMap['dateTo']          : undefined,
    updateDateFrom: filterMap['updateDateFrom']  !== '' ? filterMap['updateDateFrom']  : undefined,
    updateDateTo:   filterMap['updateDateTo']    !== '' ? filterMap['updateDateTo']    : undefined,
    offset:         filterMap['offset']          !== '' ? filterMap['offset']          : 0,
    limit:          filterMap['limit']           !== '' ? filterMap['limit']           : 50
  };

  const query = buildQuery(params);
  const result = callApi('get', '/orders' + query, null);

  if (!Array.isArray(result)) {
    SpreadsheetApp.getUi().alert('取得に失敗しました。\n' + JSON.stringify(result));
    return;
  }

  // 3行目以降をクリアしてから書き込む
  const dataStartRow = 3;
  if (sheet.getLastRow() >= dataStartRow) {
    sheet.getRange(dataStartRow, 1, sheet.getLastRow() - dataStartRow + 1, headers.length).clearContent().setBackground(null);
  }

  if (result.length === 0) {
    SpreadsheetApp.getUi().alert('該当する注文はありません。');
    return;
  }

  const outputHeaders = [
    'order_id', 'create_date', 'update_date', 'status',
    'subtotal', 'tax', 'postage', 'total',
    'items（商品名/数量/価格）',
    'shipping.receiver', 'shipping.address', 'shipping.post_code',
    'shipping.phone', 'shipping.delivery_company',
    'shipping.tracking_code', 'shipping.expected_date', 'shipping.despatch_date'
  ];

  // ヘッダーが未設定の場合は書き込む
  const currentHeaders = sheet.getRange(1, 1, 1, outputHeaders.length).getValues()[0];
  if (currentHeaders[0] === '') {
    sheet.getRange(1, 1, 1, outputHeaders.length).setValues([outputHeaders]);
    sheet.getRange(1, 1, 1, outputHeaders.length).setFontWeight('bold').setBackground('#cfe2f3');
  }

  const rows = result.map(order => {
    const itemSummary = (order.items || [])
      .map(it => `${it.item_name} x${it.item_quantity} (¥${it.item_price})`)
      .join(' / ');
    const s = order.shipping || {};
    return [
      order.order_id,
      order.create_date,
      order.update_date,
      order.status,
      order.subtotal, order.tax, order.postage, order.total,
      itemSummary,
      s.receiver, s.address, s.post_code,
      s.phone, s.delivery_company,
      s.tracking_code, s.expected_date, s.despatch_date
    ];
  });

  sheet.getRange(dataStartRow, 1, rows.length, outputHeaders.length).setValues(rows);
  appendLog('注文一覧取得', result.length, true, 'status=' + (params.status !== undefined ? params.status : 0) + ' limit=' + params.limit);
  SpreadsheetApp.getUi().alert(result.length + '件の注文を取得しました。');
}

/**
 * 出荷済み登録シートのデータをAPIに送信する
 * PUT /public/v1/orders
 */
function markAsShipped() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ORDER_SHIP_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「出荷済み登録」シートが見つかりません。'); return; }

  const rows = readSheetData(sheet, 1, 2);
  if (rows.length === 0) { SpreadsheetApp.getUi().alert('データがありません。'); return; }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const resultCol = headers.indexOf('結果') + 1;

  const payload = rows.map((row, i) => {
    const orderId      = String(row['order_id']        || '').trim();
    const trackingCode = String(row['tracking_code']   || '').trim();
    const deliveryCo   = String(row['delivery_company']|| '').trim();
    if (!orderId || !trackingCode || !deliveryCo) {
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, false, 'order_id / tracking_code / delivery_company は必須です');
      return null;
    }
    const obj = { order_id: orderId, tracking_code: trackingCode, delivery_company: deliveryCo };
    if (row['despatch_date']) {
      obj.despatch_date = row['despatch_date'] instanceof Date
        ? Utilities.formatDate(row['despatch_date'], 'Asia/Tokyo', 'yyyy-MM-dd')
        : String(row['despatch_date']);
    }
    return obj;
  }).filter(Boolean);

  if (payload.length === 0) return;

  const result = callApi('put', '/orders', payload);
  const success = result.status_code === 200;

  if (success) {
    rows.forEach((_, i) => {
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, true, '出荷済みに更新しました');
    });
    appendLog('出荷済み登録', payload.length, true, '');
    SpreadsheetApp.getUi().alert('出荷済みに更新しました。');
  } else {
    // エラー詳細を各行に書き込む
    const details = {};
    (result.details || []).forEach(d => { details[d.order_id] = d.message; });
    rows.forEach((row, i) => {
      const orderId = String(row['order_id'] || '').trim();
      const msg = details[orderId] || (result.message || JSON.stringify(result));
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, false, 'エラー: ' + msg);
    });
    appendLog('出荷済み登録', payload.length, false, result.message || JSON.stringify(result));
    SpreadsheetApp.getUi().alert('一部またはすべてでエラーが発生しました。');
  }
}

/**
 * 注文キャンセルシートのデータをAPIに送信する
 * DELETE /public/v1/orders
 */
function cancelOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ORDER_CANCEL_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「注文キャンセル」シートが見つかりません。'); return; }

  const rows = readSheetData(sheet, 1, 2);
  if (rows.length === 0) { SpreadsheetApp.getUi().alert('データがありません。'); return; }

  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert('確認', rows.length + '件の注文をキャンセルします。よろしいですか？', ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const resultCol = headers.indexOf('結果') + 1;

  const payload = rows.map((row, i) => {
    const orderId = String(row['order_id'] || '').trim();
    if (!orderId) {
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, false, 'order_id は必須です');
      return null;
    }
    const obj = { order_id: orderId };
    const reason = toCancelReason(row['cancel_reason']);
    if (reason !== undefined) obj.cancel_reason = reason;
    return obj;
  }).filter(Boolean);

  if (payload.length === 0) return;

  const result = callApi('delete', '/orders', payload);
  const success = result.status_code === 200;

  if (success) {
    rows.forEach((_, i) => {
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, true, 'キャンセル済み');
    });
    appendLog('注文キャンセル', payload.length, true, '');
    SpreadsheetApp.getUi().alert('注文をキャンセルしました。');
  } else {
    const details = {};
    (result.details || []).forEach(d => { details[d.order_id] = d.message; });
    rows.forEach((row, i) => {
      const orderId = String(row['order_id'] || '').trim();
      const msg = details[orderId] || (result.message || JSON.stringify(result));
      if (resultCol > 0) writeResult(sheet, 2 + i, resultCol, false, 'エラー: ' + msg);
    });
    appendLog('注文キャンセル', payload.length, false, result.message || JSON.stringify(result));
    SpreadsheetApp.getUi().alert('一部またはすべてでエラーが発生しました。');
  }
}
