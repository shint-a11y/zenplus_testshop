// ---- log.gs ----
// 操作ログ：全API操作を「操作ログ」シートに記録する

const LOG_SHEET_NAME = '操作ログ';

// ログの列定義
const LOG_COLS = {
  TIMESTAMP  : 1,  // A: 日時
  OPERATOR   : 2,  // B: 実行者（Googleアカウント）
  OPERATION  : 3,  // C: 操作種別
  COUNT      : 4,  // D: 件数
  JOB_ID     : 5,  // E: job_id（商品系のみ）
  STATUS     : 6,  // F: 結果
  DETAIL     : 7,  // G: 詳細・エラーメッセージ
};

/**
 * 操作ログを1行追記する
 * @param {string} operation  操作名（例: '商品登録', '注文一覧取得'）
 * @param {number} count      対象件数
 * @param {boolean} success   成功 / 失敗
 * @param {string} detail     job_id、エラー文言など
 * @param {number|null} jobId job_id（商品系操作の場合）
 */
function appendLog(operation, count, success, detail, jobId) {
  try {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = _getOrCreateLogSheet(ss);

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    const operator  = Session.getActiveUser().getEmail() || '（不明）';
    const statusLabel = success ? '✅ 成功' : '❌ 失敗';

    const row = [
      timestamp,
      operator,
      operation,
      count,
      jobId  || '',
      statusLabel,
      detail || ''
    ];

    const lastRow    = sheet.getLastRow();
    const insertRow  = lastRow + 1;
    sheet.getRange(insertRow, 1, 1, row.length).setValues([row]);

    // 行の背景色
    const bg = success ? '#d9ead3' : '#fce8e6';
    sheet.getRange(insertRow, LOG_COLS.STATUS).setBackground(bg);

  } catch (e) {
    // ログ記録の失敗は握り潰す（本来の操作を止めない）
    console.error('ログ記録に失敗: ' + e.message);
  }
}

/**
 * 操作ログシートを取得する（なければ作成してヘッダーを設定）
 */
function _getOrCreateLogSheet(ss) {
  let sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET_NAME);
    _setupLogSheetHeader(sheet);
  }
  return sheet;
}

/**
 * ログシートのヘッダーと書式を設定する
 */
function _setupLogSheetHeader(sheet) {
  const headers = ['日時', '実行者', '操作', '件数', 'job_id', '結果', '詳細'];
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#434343');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);

  // 列幅
  sheet.setColumnWidth(LOG_COLS.TIMESTAMP, 160);
  sheet.setColumnWidth(LOG_COLS.OPERATOR,  200);
  sheet.setColumnWidth(LOG_COLS.OPERATION, 130);
  sheet.setColumnWidth(LOG_COLS.COUNT,      60);
  sheet.setColumnWidth(LOG_COLS.JOB_ID,    100);
  sheet.setColumnWidth(LOG_COLS.STATUS,     80);
  sheet.setColumnWidth(LOG_COLS.DETAIL,    400);
}

/**
 * ログシートを初期化する（メニューから呼び出し可能）
 * ヘッダーだけ残してデータ行を全削除する
 */
function clearLog() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert('ログ削除', '操作ログをすべて削除しますか？', ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) { ui.alert('操作ログシートが見つかりません。'); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  ui.alert('操作ログを削除しました。');
}

/**
 * ログシートをアクティブにして表示する
 */
function showLog() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = _getOrCreateLogSheet(ss);
  ss.setActiveSheet(sheet);
}
