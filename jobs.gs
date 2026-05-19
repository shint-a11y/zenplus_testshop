// ---- jobs.gs ----
// ジョブステータス確認 GET /public/v1/items/jobs/{job_id}

const JOB_SHEET = 'ジョブ確認';

/**
 * ジョブ確認シートに入力されたjob_idでステータスを確認し、結果を書き込む
 * B列にjob_idが入っている行を全件処理する
 */
function checkJobStatus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(JOB_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('「ジョブ確認」シートが見つかりません。'); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { SpreadsheetApp.getUi().alert('確認するjob_idがありません。'); return; }

  // 列構成: A=入力job_id, B=job_status, C=処理総数, D=成功数, E=エラー数, F=エラー詳細
  let processed = 0;
  for (let row = 2; row <= lastRow; row++) {
    const jobId = sheet.getRange(row, 1).getValue();
    if (!jobId) continue;

    try {
      const result = callApi('get', '/items/jobs/' + jobId, null);

      if (result.status_code === 200) {
        sheet.getRange(row, 2).setValue(result.job_status);
        sheet.getRange(row, 3).setValue(result.total_item_count    || 0);
        sheet.getRange(row, 4).setValue(result.uploaded_item_count || 0);
        sheet.getRange(row, 5).setValue(result.error_item_count    || 0);

        // エラー詳細の整形
        let errorText = '';
        if (result.general_errors && result.general_errors.length > 0) {
          errorText += '全体エラー: ' + result.general_errors.join(', ') + '\n';
        }
        if (result.item_errors && Object.keys(result.item_errors).length > 0) {
          Object.entries(result.item_errors).forEach(([itemId, errs]) => {
            errorText += itemId + ': ' + (Array.isArray(errs) ? errs.join(' / ') : errs) + '\n';
          });
        }
        sheet.getRange(row, 6).setValue(errorText.trim());

        // ステータスに応じた背景色
        const statusCell = sheet.getRange(row, 2);
        switch (result.job_status) {
          case 'Success':        statusCell.setBackground('#d9ead3'); break;
          case 'PartialSuccess': statusCell.setBackground('#fff2cc'); break;
          case 'Failure':        statusCell.setBackground('#fce8e6'); break;
          default:               statusCell.setBackground('#cfe2f3'); break; // Processing
        }

        const jobSuccess = result.job_status === 'Success' || result.job_status === 'PartialSuccess';
        const logDetail  = 'job_status: ' + result.job_status
          + '　成功: ' + (result.uploaded_item_count || 0)
          + '件　エラー: ' + (result.error_item_count || 0) + '件'
          + (errorText ? '　' + errorText.trim() : '');
        appendLog('ジョブ確認', result.total_item_count || 0, jobSuccess, logDetail, jobId);

      } else if (result.status_code === 404) {
        sheet.getRange(row, 2).setValue('job_id が見つかりません').setBackground('#fce8e6');
        appendLog('ジョブ確認', 0, false, 'job_id ' + jobId + ' が見つかりません', jobId);
      } else if (result.status_code === 401) {
        sheet.getRange(row, 2).setValue('APIキーが不正').setBackground('#fce8e6');
        appendLog('ジョブ確認', 0, false, 'APIキーが不正', jobId);
      } else {
        sheet.getRange(row, 2).setValue('エラー: ' + JSON.stringify(result)).setBackground('#fce8e6');
        appendLog('ジョブ確認', 0, false, JSON.stringify(result), jobId);
      }
    } catch (e) {
      sheet.getRange(row, 2).setValue('例外: ' + e.message).setBackground('#fce8e6');
      appendLog('ジョブ確認', 0, false, '例外: ' + e.message, jobId);
    }

    processed++;
    if (row < lastRow) Utilities.sleep(1100); // レート制限対応
  }

  SpreadsheetApp.getUi().alert(processed + '件のジョブを確認しました。');
}
