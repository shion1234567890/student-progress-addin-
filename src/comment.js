// ============================================================
// comment.js — コメント生成・課題生成ロジック
// ============================================================

const CommentEngine = (() => {

  // ----------------------------------------------------------
  // 16パターン コメントテンプレート
  // [進捗段階0-3][達成段階0-3]
  // 進捗: 0=未着手(<10%), 1=低(10-49%), 2=中(50-74%), 3=高(75%+)
  // 達成: 0=未達(<25%), 1=低(25-49%), 2=中(50-74%), 3=高(75%+)
  // ----------------------------------------------------------
  const COMMENTS = [
    // 進捗: 未着手
    ['まだ始まっていません。今すぐ第一歩を踏み出しましょう！',
     '今すぐ始めましょう。小さな一文から書き始めてみて！',
     '開始できていません。サンプルを参考にまず着手しよう。',
     'まだ未着手です。早めに始めると後が楽になりますよ！'],
    // 進捗: 低
    ['序盤です。内容をもう少し充実させましょう。',
     '少し進みました！このペースで続けて量を増やそう。',
     '内容は良好。あとは作業量を増やすことが課題です！',
     '質は高い！あとはもっと書いて量を増やしましょう。'],
    // 進捗: 中
    ['折り返し地点です。内容の質を上げていきましょう。',
     '中盤まで来ました！キーワードを意識して進めよう。',
     '順調に進んでいます。完成形をイメージして仕上げよう。',
     '進捗・内容ともに良好！ゴールまであと一踏ん張り。'],
    // 進捗: 高
    ['もう少しで完成！内容をさらに磨いてみましょう。',
     '高い進捗率です！あとは内容の精度を上げていこう。',
     'ほぼ完成間近！細部を確認して仕上げの作業をしよう。',
     '素晴らしい完成度！細部の磨きをかけたら完璧です。']
  ];

  // ----------------------------------------------------------
  // 課題テンプレート（難易度別）
  // ----------------------------------------------------------
  const TASK_TEMPLATES = {
    easy: [
      '【穴埋め問題】\n以下の文章の空欄を埋めてください。\n\n{tool}の基本操作では、【　　】を使って文書を保存します。また、文字を強調するには【　　】機能を使います。',
      '【選択問題】\n正しい説明を1つ選んでください。\n\nA. {tool}では文書の自動保存ができない\nB. {tool}ではキーボードショートカットが使える\nC. {tool}では1つのファイルに1ページしか作れない\nD. {tool}では画像を挿入できない'
    ],
    medium: [
      '【記述問題（短文）】\n{tool}を使う利点を2点挙げ、それぞれ1〜2文で説明してください。（各50文字以内）',
      '【応用問題】\n{tool}で今回の課題をより効果的に仕上げるための工夫を3つ考え、具体的に説明してください。'
    ],
    hard: [
      '【論述問題】\n{tool}の機能を活用して業務効率化を実現する方法について、具体的な事例を挙げながら200文字以上で論じてください。',
      '【制作課題】\n今回の課題を発展させ、{tool}の上級機能（スタイル・テンプレート・マクロ等）を1つ以上使って改良版を作成してください。改良点を100文字以上で説明すること。'
    ]
  };

  // ----------------------------------------------------------
  // コメントを生成（ルールベース）
  // ----------------------------------------------------------
  function generateComment(progressPct, achievementPct) {
    const progIdx = progressPct   < 10 ? 0 : progressPct   < 50 ? 1 : progressPct   < 75 ? 2 : 3;
    const achIdx  = achievementPct < 25 ? 0 : achievementPct < 50 ? 1 : achievementPct < 75 ? 2 : 3;
    return COMMENTS[progIdx][achIdx];
  }

  // ----------------------------------------------------------
  // Claude API でコメントを強化（GAS経由）
  // ----------------------------------------------------------
  async function generateCommentWithAI(progressPct, achievementPct, toolType) {
    const base = generateComment(progressPct, achievementPct);

    try {
      const res = await fetch(CONFIG.GAS_URL, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({
          action:      'generate_comment',
          progress:    progressPct,
          achievement: achievementPct,
          tool:        toolType,
          base_comment: base
        })
      });
      const data = await res.json();
      return data.comment || base;
    } catch {
      return base; // API失敗時はルールベースで返す
    }
  }

  // ----------------------------------------------------------
  // 課題を生成
  // ----------------------------------------------------------
  async function generateTask(achievementPct, toolType) {
    const level = achievementPct < 50 ? 'easy' : achievementPct < 75 ? 'medium' : 'hard';
    const toolLabel = { word: 'Word', excel: 'Excel', ppt: 'PowerPoint' }[toolType] || toolType;

    // テンプレートをランダム選択
    const templates = TASK_TEMPLATES[level];
    const base = templates[Math.floor(Math.random() * templates.length)]
                  .replace(/{tool}/g, toolLabel);

    try {
      const res = await fetch(CONFIG.GAS_URL, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({
          action:      'generate_task',
          achievement: achievementPct,
          tool:        toolType,
          level:       level,
          base_task:   base
        })
      });
      const data = await res.json();
      return data.task || base;
    } catch {
      return base;
    }
  }

  return { generateComment, generateCommentWithAI, generateTask };
})();
