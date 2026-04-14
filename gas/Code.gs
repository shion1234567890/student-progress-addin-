// ============================================================
// Code.gs — Google Apps Script メインファイル
//
// 【デプロイ手順】
// 1. Google スプレッドシートを新規作成
// 2. 拡張機能 → Apps Script を開く
// 3. このファイルの内容を貼り付け
// 4. SPREADSHEET_ID と CLAUDE_API_KEY を設定
// 5. デプロイ → 新しいデプロイ → ウェブアプリ
//    実行ユーザー: 自分 / アクセス権: 全員（匿名を含む）
// 6. デプロイURLを config.js の GAS_URL に貼る
// ============================================================

// ============================================================
// ★ 設定（ここだけ書き換えてください）
// ============================================================
const SPREADSHEET_ID  = 'YOUR_SPREADSHEET_ID';   // スプレッドシートのID
const CLAUDE_API_KEY  = 'YOUR_CLAUDE_API_KEY';    // Anthropic APIキー

// シート名（変更不要）
const SHEET_ROSTER    = '名簿';
const SHEET_PROGRESS  = '進捗データ';

// ============================================================
// HTTP POST 受信ハンドラ
// ============================================================
function doPost(e) {
  const headers = {
    'Access-Control-Allow-Origin':  '*',
    'Access-Control-Allow-Methods': 'POST',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Content-Type': 'application/json'
  };

  try {
    const data = JSON.parse(e.postData.contents);
    let result;

    switch (data.action) {
      case 'verify_sso':      result = verifySSOToken(data.token);        break;
      case 'verify_manual':   result = verifyManualId(data.studentId);    break;
      case 'save_progress':   result = saveProgress(data);                break;
      case 'generate_comment':result = generateComment(data);             break;
      case 'generate_task':   result = generateTask(data);                break;
      default:
        result = { error: 'Unknown action: ' + data.action };
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('doPost エラー: ' + err.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// HTTP GET（疎通確認用）
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', version: '1.0.0' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// SSO トークン検証 → JWTデコード → 名簿照合
// ============================================================
function verifySSOToken(token) {
  if (!token) return { valid: false, reason: 'no_token' };

  try {
    // JWTのペイロード部分をデコード（Base64url）
    const parts   = token.split('.');
    if (parts.length < 2) return { valid: false, reason: 'invalid_jwt' };

    // Base64urlデコード（パディングを補完）
    let b64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    while (b64.length % 4) b64 += '=';

    const payload = JSON.parse(
      Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString()
    );

    // メールアドレスを取得（Microsoftの場合 preferred_username または email）
    const email = (payload.preferred_username || payload.email || payload.upn || '').toLowerCase().trim();
    if (!email) return { valid: false, reason: 'no_email_in_token' };

    Logger.log('SSO検証: ' + email);
    return lookupByEmail(email);

  } catch (err) {
    Logger.log('JWT デコードエラー: ' + err);
    return { valid: false, reason: 'jwt_decode_error' };
  }
}

// ============================================================
// 手動学籍番号照合
// ============================================================
function verifyManualId(studentId) {
  if (!studentId) return { valid: false, reason: 'no_student_id' };

  const sheet = getSheet(SHEET_ROSTER);
  const rows  = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toUpperCase() === studentId.toUpperCase()) {
      if (!_isRegistered(rows[i][4])) return { valid: false, reason: 'not_registered' };
      return { valid: true, studentId: rows[i][0], name: rows[i][1], email: rows[i][2] };
    }
  }
  return { valid: false, reason: 'not_found' };
}

// ============================================================
// メールアドレスで名簿を検索
// ============================================================
function lookupByEmail(email) {
  const sheet = getSheet(SHEET_ROSTER);
  const rows  = sheet.getDataRange().getValues();
  // 列: [A]student_id, [B]name, [C]email, [D]microsoft_account, [E]registered

  for (let i = 1; i < rows.length; i++) {
    const rowEmail = String(rows[i][2] || '').toLowerCase().trim();
    const rowMSA   = String(rows[i][3] || '').toLowerCase().trim();

    if (rowEmail === email || rowMSA === email) {
      if (!_isRegistered(rows[i][4])) return { valid: false, reason: 'not_registered' };
      return { valid: true, studentId: rows[i][0], name: rows[i][1], email: rows[i][2] };
    }
  }
  return { valid: false, reason: 'not_found', queriedEmail: email };
}

function _isRegistered(val) {
  return val === true || String(val).toUpperCase() === 'TRUE';
}

// ============================================================
// 進捗データを保存（Upsert: 同じstudent_id+assignment_idがあれば更新）
// ============================================================
function saveProgress(data) {
  const sheet = getSheet(SHEET_PROGRESS);
  const rows  = sheet.getDataRange().getValues();

  // 既存行を検索
  let targetRow = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.student_id && rows[i][1] === data.assignment_id) {
      targetRow = i + 1; // シートの行番号（1始まり）
      break;
    }
  }

  const rowData = [
    data.student_id,       // A: 学生ID
    data.assignment_id,    // B: 課題ID
    data.tool_type,        // C: ツール種別
    data.progress_pct,     // D: 進捗度
    data.achievement_pct,  // E: 達成度
    data.work_minutes,     // F: 作業時間（分）
    data.idle_minutes,     // G: 放置時間（分）
    '',                    // H: コメント（generate_commentで更新）
    data.start_time,       // I: 開始時刻
    data.last_updated,     // J: 最終更新時刻
    '',                    // K: 課題テキスト（generate_taskで更新）
    data.session_count     // L: セッション数
  ];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }

  return { success: true };
}

// ============================================================
// Claude API でコメントを生成
// ============================================================
function generateComment(data) {
  const prompt = `あなたは日本の大学の教員アシスタントです。
学生の課題状況に対して、励ましと改善アドバイスを含む短いコメントを生成してください。

ツール: ${data.tool}
進捗度: ${data.progress}%
達成度: ${data.achievement}%
ベースコメント: ${data.base_comment}

条件:
- 20〜50文字で書くこと
- ポジティブな言葉で始める
- 具体的な改善点を1つ含める
- です・ます調
- コメント文のみ返答（余計な説明不要）`;

  const comment = callClaude(prompt, 100);

  // スプレッドシートのH列を更新
  if (data.student_id && data.assignment_id) {
    _updateCell(data.student_id, data.assignment_id, 8, comment); // H列=8
  }

  return { comment };
}

// ============================================================
// Claude API で課題を生成
// ============================================================
function generateTask(data) {
  const levelLabel = { easy: '初級', medium: '中級', hard: '上級' }[data.level] || '中級';

  const prompt = `あなたは日本の大学の教員です。
${data.tool}を使った課題の追加問題を1問生成してください。

難易度: ${levelLabel}（達成度${data.achievement}%の学生向け）
ベース問題: ${data.base_task}

条件:
- 具体的で取り組みやすい問題にする
- 問題文のみ返答（解答例不要）
- 200文字以内`;

  const task = callClaude(prompt, 300);

  // スプレッドシートのK列を更新
  if (data.student_id && data.assignment_id) {
    _updateCell(data.student_id, data.assignment_id, 11, task); // K列=11
  }

  return { task };
}

// ============================================================
// Claude API 呼び出し共通関数
// ============================================================
function callClaude(prompt, maxTokens) {
  try {
    const response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method:  'post',
      headers: {
        'Content-Type':      'application/json',
        'x-api-key':         CLAUDE_API_KEY,
        'anthropic-version': '2023-06-01'
      },
      payload: JSON.stringify({
        model:      'claude-haiku-4-5-20251001',  // 高速・低コスト
        max_tokens: maxTokens,
        messages: [{ role: 'user', content: prompt }]
      }),
      muteHttpExceptions: true
    });

    const data = JSON.parse(response.getContentText());
    if (data.content && data.content[0]) {
      return data.content[0].text.trim();
    }
    Logger.log('Claude APIレスポンス異常: ' + response.getContentText());
    return null;

  } catch (err) {
    Logger.log('Claude API エラー: ' + err);
    return null;
  }
}

// ============================================================
// ユーティリティ
// ============================================================
function getSheet(name) {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  let   sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    _initSheet(sheet, name);
  }
  return sheet;
}

function _initSheet(sheet, name) {
  if (name === SHEET_ROSTER) {
    sheet.appendRow(['student_id', 'name', 'email', 'microsoft_account', 'registered']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
  }
  if (name === SHEET_PROGRESS) {
    sheet.appendRow([
      'student_id', 'assignment_id', 'tool_type',
      'progress_pct', 'achievement_pct',
      'work_minutes', 'idle_minutes',
      'comment', 'start_time', 'last_updated',
      'task_generated', 'session_count'
    ]);
    sheet.getRange(1, 1, 1, 12).setFontWeight('bold');
  }
}

function _updateCell(studentId, assignmentId, col, value) {
  if (!value) return;
  const sheet = getSheet(SHEET_PROGRESS);
  const rows  = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === studentId && rows[i][1] === assignmentId) {
      sheet.getRange(i + 1, col).setValue(value);
      return;
    }
  }
}
