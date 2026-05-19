// ---- utils.gs ----
// 共通ユーティリティ

/**
 * 設定シートからAPIキーとベースURLを取得する
 */
function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('設定');
  if (!sheet) throw new Error('「設定」シートが見つかりません。');
  const apiKey = sheet.getRange('B1').getValue();
  const baseUrl = sheet.getRange('B2').getValue() || 'https://api.zenplus.jp/public/v1';
  if (!apiKey) throw new Error('設定シートのB1にAPIキーを入力してください。');
  return { apiKey, baseUrl };
}

/**
 * セルに結果を書き込む（✅/❌プレフィックス付き）
 */
function writeResult(sheet, row, col, success, message) {
  const cell = sheet.getRange(row, col);
  if (success) {
    cell.setValue('✅ ' + message);
    cell.setBackground('#d9ead3');
  } else {
    cell.setValue('❌ ' + message);
    cell.setBackground('#fce8e6');
  }
}

/**
 * シートの指定行範囲のデータを { header: value } の配列で返す
 * @param {Sheet} sheet
 * @param {number} headerRow  ヘッダー行番号
 * @param {number} dataStartRow  データ開始行番号
 * @returns {Array<Object>}
 */
function readSheetData(sheet, headerRow, dataStartRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) return [];
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  const rows = sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastCol).getValues();
  return rows
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { if (h) obj[h] = row[i]; });
      return obj;
    })
    .filter(obj => Object.values(obj).some(v => v !== '' && v !== null));
}

/**
 * 配列をchunkSizeごとに分割する
 */
function chunkArray(arr, chunkSize) {
  const result = [];
  for (let i = 0; i < arr.length; i += chunkSize) {
    result.push(arr.slice(i, i + chunkSize));
  }
  return result;
}

/**
 * キャンセル理由のラベルを数値に変換する
 * セルに日本語ラベルまたは数値どちらで入れてもOK
 */
function toCancelReason(val) {
  const map = {
    '在庫切れ': 1, '在庫不足': 2, '価格変更': 3,
    '送料変更': 4, '入荷遅れ': 5, '顧客都合': 6
  };
  if (typeof val === 'number' && val >= 1 && val <= 6) return val;
  if (typeof val === 'string' && map[val.trim()]) return map[val.trim()];
  return undefined;
}
