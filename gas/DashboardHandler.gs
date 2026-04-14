// ============================================================
// DashboardHandler.gs — ダッシュボード用GETハンドラ
// Code.gs と同じGASプロジェクトに追加してください
// ============================================================

// doGet をこちらに上書き（Code.gsのdoGetを削除してこれに置き換え）
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;

  // CORSヘッダー付きのレスポンス生成
  const output = (data) => ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);

  if (action === 'get_all') {
    // 全進捗データを返す
    try {
      const sheet = getSheet(SHEET_PROGRESS);
      const rows  = sheet.getDataRange().getValues();
      // ヘッダー行を除いたデータを返す
      return output({ rows: rows.slice(1) });
    } catch (err) {
      return output({ error: err.toString() });
    }
  }

  // デフォルト: 疎通確認
  return output({ status: 'ok', version: '1.0.0', time: new Date().toISOString() });
}
