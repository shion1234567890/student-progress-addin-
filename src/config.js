// ============================================================
// config.js — 設定ファイル（ここだけ書き換えれば動く）
// ============================================================

const CONFIG = {

  // ① Google Apps Script のデプロイURL
  // GASをWebアプリとしてデプロイした後のURLを貼り付けてください
  GAS_URL: 'https://script.google.com/macros/s/AKfycby5hCHc7MRkDB8kaeT6_ZXGwovK53-EkxY1BAhN7aOfCdIZ19g7xwasgXOciJvpFgOL/exec',

  // ② 課題設定（教員が授業ごとに変更）
  ASSIGNMENT: {
    id:   'HW01',           // 課題ID（スプレッドシートの識別子になります）
    name: '第1回課題',      // 表示名

    // ツール別の「満点」基準
    word: {
      targetChars:     1000,   // 目標文字数
      targetParagraphs:  10,   // 目標段落数
      // 達成度判定キーワード（このうちいくつ含まれているかで達成度計算）
      keywords: ['情報', 'データ', 'システム', '分析', '活用']
    },
    excel: {
      targetCells:      50,    // 目標入力セル数
      // 正解シートのシート名（Excelファイル内に「answer」シートがある場合に比較）
      answerSheetName: 'answer'
    },
    ppt: {
      targetSlides:     10,    // 目標スライド枚数
      // 必須要素（タイトル・本文・画像の有無をチェック）
      requiredElements: ['title', 'body', 'image']
    }
  },

  // ③ 放置検知の閾値（ミリ秒）
  IDLE_THRESHOLD_MS: 5 * 60 * 1000,   // 5分

  // ④ GASへの自動送信間隔（ミリ秒）
  SYNC_INTERVAL_MS: 60 * 1000,         // 1分ごとに保存

};
