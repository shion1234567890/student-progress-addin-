// ============================================================
// ui.js — UI 更新ヘルパー
// ============================================================

const UI = (() => {

  // ----------------------------------------------------------
  // ユーザー情報を表示
  // ----------------------------------------------------------
  function showUser(user) {
    const el = document.getElementById('user-info');
    if (!el) return;
    el.innerHTML = `
      <div class="user-avatar">${user.name.charAt(0)}</div>
      <div class="user-details">
        <div class="user-name">${user.name}</div>
        <div class="user-id">${user.studentId}</div>
      </div>
    `;
    el.style.display = 'flex';
    document.getElementById('login-pane').style.display  = 'none';
    document.getElementById('main-pane').style.display   = 'flex';
  }

  // ----------------------------------------------------------
  // 進捗バーを更新
  // ----------------------------------------------------------
  function updateProgress(pct) {
    const bar   = document.getElementById('progress-bar-fill');
    const label = document.getElementById('progress-label');
    if (!bar || !label) return;
    bar.style.width  = pct + '%';
    bar.style.background = pct >= 75 ? 'var(--c-green)' : pct >= 50 ? 'var(--c-amber)' : 'var(--c-red)';
    label.textContent = pct + '%';
  }

  // ----------------------------------------------------------
  // 達成度ゲージを更新
  // ----------------------------------------------------------
  function updateAchievement(pct) {
    const bar   = document.getElementById('achievement-bar-fill');
    const label = document.getElementById('achievement-label');
    if (!bar || !label) return;
    bar.style.width  = pct + '%';
    bar.style.background = pct >= 75 ? 'var(--c-green)' : pct >= 50 ? 'var(--c-amber)' : 'var(--c-red)';
    label.textContent = pct + '%';
  }

  // ----------------------------------------------------------
  // ステータステキストを更新
  // ----------------------------------------------------------
  function updateStatus(msg) {
    const el = document.getElementById('status-text');
    if (el) el.textContent = msg;
  }

  // ----------------------------------------------------------
  // コメントを表示
  // ----------------------------------------------------------
  function showComment(comment) {
    const el = document.getElementById('comment-text');
    if (el) {
      el.textContent = comment;
      el.closest('.comment-box').style.display = 'block';
    }
  }

  // ----------------------------------------------------------
  // 課題を表示
  // ----------------------------------------------------------
  function showTask(task) {
    const el = document.getElementById('task-text');
    if (el) {
      el.innerHTML = task.replace(/\n/g, '<br>');
      el.closest('.task-box').style.display = 'block';
    }
  }

  // ----------------------------------------------------------
  // 放置警告を表示
  // ----------------------------------------------------------
  function showIdleWarning(minutes) {
    const el = document.getElementById('idle-warning');
    if (el) {
      el.textContent = `${minutes}分間操作がありません`;
      el.style.display = 'block';
    }
  }

  function clearIdleWarning() {
    const el = document.getElementById('idle-warning');
    if (el) el.style.display = 'none';
  }

  // ----------------------------------------------------------
  // エラーパネルを表示
  // ----------------------------------------------------------
  function showError(msg) {
    const el = document.getElementById('error-text');
    if (el) {
      el.textContent = msg;
      el.closest('.error-box').style.display = 'block';
    }
  }

  // ----------------------------------------------------------
  // ローディングスピナーの表示・非表示
  // ----------------------------------------------------------
  function showLoading(msg = '読み込み中...') {
    const el = document.getElementById('loading-overlay');
    const txt = document.getElementById('loading-text');
    if (el)  el.style.display = 'flex';
    if (txt) txt.textContent  = msg;
  }

  function hideLoading() {
    const el = document.getElementById('loading-overlay');
    if (el) el.style.display = 'none';
  }

  // ----------------------------------------------------------
  // 作業時間を更新（毎分呼ばれる）
  // ----------------------------------------------------------
  function updateWorkTime() {
    const s = Tracker.getState();
    if (!s.startTime) return;
    const totalMin = Math.round((Date.now() - s.startTime) / 60000);
    const idleMin  = Math.round(s.totalIdleMs / 60000);
    const workMin  = Math.max(0, totalMin - idleMin);

    const el = document.getElementById('work-time');
    if (el) el.textContent = `作業 ${workMin}分 / 放置 ${idleMin}分`;
  }

  return {
    showUser, updateProgress, updateAchievement,
    updateStatus, showComment, showTask,
    showIdleWarning, clearIdleWarning,
    showError, showLoading, hideLoading, updateWorkTime
  };
})();
