// ============================================================
// auth.js — Microsoft SSO 認証モジュール
// Word / Excel / PowerPoint 共通
// ============================================================

const Auth = (() => {

  // ログイン済みユーザー情報をメモリにキャッシュ
  let _currentUser = null;

  // ----------------------------------------------------------
  // 公開API: ユーザー情報を取得（キャッシュ → SSO → 手動入力の順）
  // ----------------------------------------------------------
  async function getUser() {
    if (_currentUser) return _currentUser;

    // 1. roamingSettings（Microsoftアカウント紐づきストレージ）を確認
    const cached = _loadFromRoaming();
    if (cached) {
      _currentUser = cached;
      return _currentUser;
    }

    // 2. Microsoft SSO を試みる
    try {
      const token = await Office.auth.getAccessToken({
        allowSignInPrompt:  false,
        allowConsentPrompt: false,
        forMSGraphAccess:   true
      });
      const user = await _verifyTokenWithGAS(token);
      if (user.valid) {
        _saveToRoaming(user);
        _currentUser = user;
        return _currentUser;
      }
      // 名簿に存在しない（履修外・教員など）
      throw { code: 'NOT_IN_ROSTER', message: user.reason };

    } catch (err) {
      // 13xxx系エラー = SSOが使えない環境 → 手動入力へ
      if (err.code >= 13000 || err.code === 'NOT_IN_ROSTER') {
        return await _manualLogin(err);
      }
      throw err;
    }
  }

  // ----------------------------------------------------------
  // ログアウト（キャッシュをクリア）
  // ----------------------------------------------------------
  function logout() {
    _currentUser = null;
    Office.context.roamingSettings.remove('spStudentId');
    Office.context.roamingSettings.remove('spStudentName');
    Office.context.roamingSettings.remove('spEmail');
    Office.context.roamingSettings.saveAsync();
  }

  // ----------------------------------------------------------
  // 内部: roamingSettings からキャッシュ読み込み
  // ----------------------------------------------------------
  function _loadFromRoaming() {
    const id   = Office.context.roamingSettings.get('spStudentId');
    const name = Office.context.roamingSettings.get('spStudentName');
    const email= Office.context.roamingSettings.get('spEmail');
    if (id && name) {
      return { valid: true, studentId: id, name, email: email || '' };
    }
    return null;
  }

  // ----------------------------------------------------------
  // 内部: roamingSettings へ保存
  // ----------------------------------------------------------
  function _saveToRoaming(user) {
    Office.context.roamingSettings.set('spStudentId',   user.studentId);
    Office.context.roamingSettings.set('spStudentName', user.name);
    Office.context.roamingSettings.set('spEmail',       user.email);
    Office.context.roamingSettings.saveAsync();
  }

  // ----------------------------------------------------------
  // 内部: GASにトークンを送り照合
  // ----------------------------------------------------------
  async function _verifyTokenWithGAS(token) {
    const res = await fetch(CONFIG.GAS_URL, {
      method:  'POST',
      headers: { 'Content-Type': 'application/json' },
      body:    JSON.stringify({ action: 'verify_sso', token })
    });
    if (!res.ok) throw new Error('GAS通信エラー: ' + res.status);
    return res.json();
  }

  // ----------------------------------------------------------
  // 内部: 手動ログイン（SSO不可時のフォールバック）
  // ----------------------------------------------------------
  async function _manualLogin(originalError) {
    return new Promise((resolve, reject) => {
      const pane = document.getElementById('login-pane');
      if (!pane) {
        reject(new Error('login-pane 要素が見つかりません'));
        return;
      }

      // エラー内容に応じてメッセージを変える
      const msgEl = document.getElementById('login-message');
      if (originalError && originalError.code === 'NOT_IN_ROSTER') {
        msgEl.textContent = 'このMicrosoftアカウントは名簿に登録されていません。学籍番号を入力してください。';
      } else {
        msgEl.textContent = 'SSO認証を利用できません。学籍番号を入力してください。';
      }

      pane.style.display = 'flex';

      document.getElementById('login-submit').onclick = async () => {
        const input = document.getElementById('student-id-input').value.trim().toUpperCase();
        if (!input) return;

        document.getElementById('login-submit').disabled = true;
        document.getElementById('login-submit').textContent = '確認中...';

        try {
          const res = await fetch(CONFIG.GAS_URL, {
            method:  'POST',
            headers: { 'Content-Type': 'application/json' },
            body:    JSON.stringify({ action: 'verify_manual', studentId: input })
          });
          const user = await res.json();

          if (user.valid) {
            _saveToRoaming(user);
            _currentUser = user;
            pane.style.display = 'none';
            resolve(_currentUser);
          } else {
            document.getElementById('login-error').textContent =
              '学籍番号が見つかりません。確認して再入力してください。';
            document.getElementById('login-submit').disabled = false;
            document.getElementById('login-submit').textContent = 'ログイン';
          }
        } catch (e) {
          document.getElementById('login-error').textContent =
            'ネットワークエラーが発生しました。接続を確認してください。';
          document.getElementById('login-submit').disabled = false;
          document.getElementById('login-submit').textContent = 'ログイン';
        }
      };
    });
  }

  return { getUser, logout };
})();
