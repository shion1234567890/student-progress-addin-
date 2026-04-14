// ============================================================
// tracker.js — ログ収集・進捗計算・放置検知
// ============================================================

const Tracker = (() => {

  // セッション状態
  const state = {
    studentId:     null,
    assignmentId:  null,
    toolType:      null,      // 'word' | 'excel' | 'ppt'
    startTime:     null,
    lastActivity:  null,
    idleStartTime: null,
    totalIdleMs:   0,
    sessionCount:  0,
    syncTimer:     null,
    idleCheckTimer:null,
  };

  // ----------------------------------------------------------
  // 初期化（Add-in起動時に呼ぶ）
  // ----------------------------------------------------------
  async function init(studentId) {
    state.studentId    = studentId;
    state.assignmentId = CONFIG.ASSIGNMENT.id;
    state.toolType     = _detectTool();
    state.startTime    = Date.now();
    state.lastActivity = Date.now();
    state.sessionCount++;

    // ドキュメント変更イベントの監視開始
    _attachDocumentListeners();

    // 放置検知タイマー（30秒ごとにチェック）
    state.idleCheckTimer = setInterval(_checkIdle, 30 * 1000);

    // 定期自動保存
    state.syncTimer = setInterval(syncToGAS, CONFIG.SYNC_INTERVAL_MS);

    console.log('[Tracker] 初期化完了:', state.toolType, studentId);
  }

  // ----------------------------------------------------------
  // 停止（Add-in終了時）
  // ----------------------------------------------------------
  function stop() {
    clearInterval(state.syncTimer);
    clearInterval(state.idleCheckTimer);
    syncToGAS(); // 最終データを送信
  }

  // ----------------------------------------------------------
  // GASへデータを送信
  // ----------------------------------------------------------
  async function syncToGAS() {
    if (!state.studentId) return;

    const progress    = await calcProgress();
    const achievement = await calcAchievement();
    const workMin     = Math.round((Date.now() - state.startTime - state.totalIdleMs) / 60000);
    const idleMin     = Math.round(state.totalIdleMs / 60000);

    const payload = {
      action:          'save_progress',
      student_id:      state.studentId,
      assignment_id:   state.assignmentId,
      tool_type:       state.toolType,
      progress_pct:    progress,
      achievement_pct: achievement,
      work_minutes:    Math.max(0, workMin),
      idle_minutes:    idleMin,
      start_time:      new Date(state.startTime).toISOString(),
      last_updated:    new Date().toISOString(),
      session_count:   state.sessionCount,
    };

    try {
      await fetch(CONFIG.GAS_URL, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify(payload)
      });
      UI.updateStatus('保存しました: ' + new Date().toLocaleTimeString('ja-JP'));
    } catch (e) {
      UI.updateStatus('保存失敗 — オフラインの可能性があります');
    }
  }

  // ----------------------------------------------------------
  // 進捗度を計算してUIに反映
  // ----------------------------------------------------------
  async function calcProgress() {
    let pct = 0;
    try {
      if (state.toolType === 'word') {
        pct = await _calcWordProgress();
      } else if (state.toolType === 'excel') {
        pct = await _calcExcelProgress();
      } else if (state.toolType === 'ppt') {
        pct = await _calcPptProgress();
      }
    } catch (e) {
      console.warn('[Tracker] 進捗計算エラー:', e);
    }
    pct = Math.min(100, Math.max(0, Math.round(pct)));
    UI.updateProgress(pct);
    return pct;
  }

  // ----------------------------------------------------------
  // 達成度を計算してUIに反映
  // ----------------------------------------------------------
  async function calcAchievement() {
    let pct = 0;
    try {
      if (state.toolType === 'word') {
        pct = await _calcWordAchievement();
      } else if (state.toolType === 'excel') {
        pct = await _calcExcelAchievement();
      } else if (state.toolType === 'ppt') {
        pct = await _calcPptAchievement();
      }
    } catch (e) {
      console.warn('[Tracker] 達成度計算エラー:', e);
    }
    pct = Math.min(100, Math.max(0, Math.round(pct)));
    UI.updateAchievement(pct);
    return pct;
  }

  // ----------------------------------------------------------
  // Word: 進捗度（文字数 / 目標文字数）
  // ----------------------------------------------------------
  async function _calcWordProgress() {
    return new Promise((resolve) => {
      Word.run(async (ctx) => {
        const body  = ctx.document.body;
        body.load('text');
        await ctx.sync();
        const chars = body.text.replace(/\s/g, '').length;
        resolve((chars / CONFIG.ASSIGNMENT.word.targetChars) * 100);
      });
    });
  }

  // ----------------------------------------------------------
  // Word: 達成度（キーワード一致率）
  // ----------------------------------------------------------
  async function _calcWordAchievement() {
    return new Promise((resolve) => {
      Word.run(async (ctx) => {
        const body = ctx.document.body;
        body.load('text');
        await ctx.sync();
        const text     = body.text;
        const keywords = CONFIG.ASSIGNMENT.word.keywords;
        const matched  = keywords.filter(kw => text.includes(kw)).length;

        // 達成度 = キーワード一致率(50%) + 文字数到達率(50%)
        const kwScore   = (matched / keywords.length) * 50;
        const charScore = Math.min(50, (text.replace(/\s/g,'').length / CONFIG.ASSIGNMENT.word.targetChars) * 50);
        resolve(kwScore + charScore);
      });
    });
  }

  // ----------------------------------------------------------
  // Excel: 進捗度（入力済みセル数 / 目標セル数）
  // ----------------------------------------------------------
  async function _calcExcelProgress() {
    return new Promise((resolve) => {
      Excel.run(async (ctx) => {
        const sheet     = ctx.workbook.worksheets.getActiveWorksheet();
        const usedRange = sheet.getUsedRange();
        usedRange.load(['cellCount', 'values']);
        await ctx.sync();

        // 空でないセルをカウント
        let filled = 0;
        for (const row of usedRange.values) {
          for (const cell of row) {
            if (cell !== null && cell !== '') filled++;
          }
        }
        resolve((filled / CONFIG.ASSIGNMENT.excel.targetCells) * 100);
      });
    });
  }

  // ----------------------------------------------------------
  // Excel: 達成度（answerシートとの比較）
  // ----------------------------------------------------------
  async function _calcExcelAchievement() {
    return new Promise((resolve) => {
      Excel.run(async (ctx) => {
        let answerSheet;
        try {
          answerSheet = ctx.workbook.worksheets.getItem(CONFIG.ASSIGNMENT.excel.answerSheetName);
        } catch {
          // answerシートがない場合は入力率で代用
          resolve(await _calcExcelProgress());
          return;
        }

        const active = ctx.workbook.worksheets.getActiveWorksheet();
        const aRange = answerSheet.getUsedRange();
        const sRange = active.getUsedRange();
        aRange.load('values');
        sRange.load('values');
        await ctx.sync();

        let correct = 0, total = 0;
        const aVals = aRange.values;
        const sVals = sRange.values;

        for (let r = 0; r < aVals.length; r++) {
          for (let c = 0; c < (aVals[r] || []).length; c++) {
            if (aVals[r][c] !== '' && aVals[r][c] !== null) {
              total++;
              if (sVals[r] && String(sVals[r][c]).trim() === String(aVals[r][c]).trim()) {
                correct++;
              }
            }
          }
        }
        resolve(total > 0 ? (correct / total) * 100 : 0);
      });
    });
  }

  // ----------------------------------------------------------
  // PowerPoint: 進捗度（スライド枚数 / 目標枚数）
  // ----------------------------------------------------------
  async function _calcPptProgress() {
    return new Promise((resolve) => {
      PowerPoint.run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load('items');
        await ctx.sync();
        resolve((slides.items.length / CONFIG.ASSIGNMENT.ppt.targetSlides) * 100);
      });
    });
  }

  // ----------------------------------------------------------
  // PowerPoint: 達成度（スライド数50% + 必須要素50%）
  // ----------------------------------------------------------
  async function _calcPptAchievement() {
    return new Promise((resolve) => {
      PowerPoint.run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load('items');
        await ctx.sync();

        const slideCount  = slides.items.length;
        const slideScore  = Math.min(50, (slideCount / CONFIG.ASSIGNMENT.ppt.targetSlides) * 50);

        // 必須要素チェック（タイトル・本文・画像の有無）
        // 簡易版: スライド数が目標の半分以上なら要素スコア加算
        const elemScore = slideCount >= CONFIG.ASSIGNMENT.ppt.targetSlides / 2 ? 50 : 25;

        resolve(slideScore + elemScore);
      });
    });
  }

  // ----------------------------------------------------------
  // ツール種別を自動判定
  // ----------------------------------------------------------
  function _detectTool() {
    if (typeof Word       !== 'undefined') return 'word';
    if (typeof Excel      !== 'undefined') return 'excel';
    if (typeof PowerPoint !== 'undefined') return 'ppt';
    return 'unknown';
  }

  // ----------------------------------------------------------
  // ドキュメント変更イベントを監視
  // ----------------------------------------------------------
  function _attachDocumentListeners() {
    try {
      Office.context.document.addHandlerAsync(
        Office.EventType.DocumentSelectionChanged,
        _onActivity
      );
    } catch (e) {
      // イベント未対応環境では無視
    }
  }

  function _onActivity() {
    const now = Date.now();

    // 放置から復帰した場合、放置時間を累積
    if (state.idleStartTime !== null) {
      state.totalIdleMs += now - state.idleStartTime;
      state.idleStartTime = null;
      UI.clearIdleWarning();
    }

    state.lastActivity = now;
  }

  // ----------------------------------------------------------
  // 放置検知チェック（30秒ごとに呼ばれる）
  // ----------------------------------------------------------
  function _checkIdle() {
    const sinceLastActivity = Date.now() - state.lastActivity;

    if (sinceLastActivity >= CONFIG.IDLE_THRESHOLD_MS) {
      // 放置開始時刻をセット（まだセットされていなければ）
      if (state.idleStartTime === null) {
        state.idleStartTime = state.lastActivity + CONFIG.IDLE_THRESHOLD_MS;
        UI.showIdleWarning(Math.round(sinceLastActivity / 60000));
      }
    }
  }

  // 現在の状態を取得（UIから参照用）
  function getState() { return { ...state }; }

  return { init, stop, syncToGAS, calcProgress, calcAchievement, getState };
})();
