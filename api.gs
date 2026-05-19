// ---- api.gs ----
// ZenMarket API 共通HTTPラッパー

/**
 * ZenMarket APIを呼び出す汎用関数
 * @param {string} method  'get' | 'post' | 'put' | 'delete'
 * @param {string} path    '/items' など（ベースURLを除いた部分）
 * @param {*}      payload JSON本文（オブジェクトまたは配列）。GETの場合はnull
 * @returns {Object} パースされたJSONレスポンス
 */
function callApi(method, path, payload) {
  const { apiKey, baseUrl } = getConfig();

  const options = {
    method: method,
    headers: {
      'zenplus-api-key': apiKey,
      'content-type': 'application/json'
    },
    muteHttpExceptions: true
  };

  if (payload !== null && payload !== undefined) {
    options.payload = JSON.stringify(payload);
  }

  const response = UrlFetchApp.fetch(baseUrl + path, options);
  const text = response.getContentText();

  let json;
  try {
    json = JSON.parse(text);
  } catch (e) {
    throw new Error('APIレスポンスのパースに失敗: ' + text);
  }

  // APIがPascalCase（StatusCode / Message）で返す場合もあるため小文字に統一する
  if (json.StatusCode !== undefined && json.status_code === undefined) {
    json.status_code = json.StatusCode;
  }
  if (json.Message !== undefined && json.message === undefined) {
    json.message = json.Message;
  }

  return json;
}

/**
 * クエリパラメータオブジェクトをURLクエリ文字列に変換する
 * 値が空文字・null・undefinedの場合は除外する
 */
function buildQuery(params) {
  const parts = [];
  for (const [k, v] of Object.entries(params)) {
    if (v !== '' && v !== null && v !== undefined) {
      parts.push(encodeURIComponent(k) + '=' + encodeURIComponent(v));
    }
  }
  return parts.length ? '?' + parts.join('&') : '';
}
