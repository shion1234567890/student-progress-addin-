# 学生課題進捗管理アドイン

> Microsoft Word / Excel / PowerPoint 用 Office Add-in  
> Google Sheets + Claude API でデータ管理・フィードバック生成

---

## 機能

- **自動ログイン** — Microsoft 365 SSO でアカウントを自動取得（手動入力不要）
- **進捗トラッキング** — 文字数・セル数・スライド数をリアルタイム計測
- **達成度スコア** — キーワード一致・セル比較・必須要素チェック
- **放置検知** — 5分以上の無操作を自動検出・累積
- **AI フィードバック** — Claude API で個別コメント・追加課題を自動生成
- **Google Sheets 保存** — 全データをスプレッドシートに自動同期
- **教員ダッシュボード** — 色分けでクラス全体を一覧可視化

---

## セットアップ手順

### ステップ 1: リポジトリの設定

```bash
git clone https://github.com/YOUR_GITHUB_USERNAME/student-progress-addin.git
cd student-progress-addin
```

### ステップ 2: GitHub Pages を有効化

1. GitHub リポジトリの **Settings → Pages**
2. Source: **Deploy from a branch**
3. Branch: **main / (root)**
4. 保存後、`https://YOUR_GITHUB_USERNAME.github.io/student-progress-addin/` でアクセス可能に

### ステップ 3: Google Apps Script のセットアップ

1. [Google Sheets](https://sheets.google.com) で新規スプレッドシートを作成
2. スプレッドシートIDをURLからコピー  
   `https://docs.google.com/spreadsheets/d/【ここがID】/edit`
3. **拡張機能 → Apps Script** を開く
4. `gas/Code.gs` の内容を貼り付け
5. `gas/DashboardHandler.gs` の内容を **新しいファイルとして追加**
6. 以下を書き換え:
   ```javascript
   const SPREADSHEET_ID = '【スプレッドシートID】';
   const CLAUDE_API_KEY = '【Anthropic APIキー】';
   ```
7. **デプロイ → 新しいデプロイ → ウェブアプリ**
   - 説明: `v1.0`
   - 実行ユーザー: **自分**
   - アクセスできるユーザー: **全員（匿名を含む）**
8. デプロイURLをコピー

### ステップ 4: config.js の更新

`src/config.js` を開き、GAS URLを貼り付け:

```javascript
GAS_URL: 'https://script.google.com/macros/s/【デプロイID】/exec',
```

また、課題設定も必要に応じて変更:

```javascript
ASSIGNMENT: {
  id:   'HW01',
  name: '第1回課題',
  word: {
    targetChars: 1000,
    keywords: ['情報', 'データ', 'システム', '分析', '活用']
  },
  // ...
}
```

### ステップ 5: manifest.xml の更新

`manifest.xml` の以下4箇所を書き換え:

```xml
<!-- 1. ランダムなGUIDに変更（https://www.uuidgenerator.net/ で生成） -->
<Id>【GUIDを生成して貼り付け】</Id>

<!-- 2〜4. YOUR_GITHUB_USERNAME を全て置換 -->
<!-- エディタの一括置換が便利です -->
```

### ステップ 6: Azure AD アプリ登録（IT管理者に依頼）

> ⚠️ この手順は大学のIT管理者が実施する必要があります

1. [Azure Portal](https://portal.azure.com) → **Azure Active Directory → アプリの登録**
2. 新規登録:
   - 名前: `課題進捗管理アドイン`
   - サポートされるアカウントの種類: この組織のディレクトリのみ
   - リダイレクトURI: `https://YOUR_GITHUB_USERNAME.github.io/student-progress-addin/src/taskpane.html`
3. **APIのアクセス許可 → 追加 → Microsoft Graph**
   - `User.Read`（委任済みアクセス許可）→ **管理者の同意を付与**
4. クライアントID（アプリケーションID）をコピー
5. `manifest.xml` の `WebApplicationInfo` を更新:
   ```xml
   <Id>【クライアントID】</Id>
   <Resource>api://YOUR_GITHUB_USERNAME.github.io/【クライアントID】</Resource>
   ```

### ステップ 7: 名簿シートの準備

GASをデプロイ後、自動作成される「名簿」シートに学生情報を入力:

| A: student_id | B: name    | C: email                   | D: microsoft_account       | E: registered |
|---------------|------------|----------------------------|----------------------------|---------------|
| S2024001      | 田中 花子  | tanaka@univ.ac.jp          | tanaka@univ.ac.jp          | TRUE          |
| S2024002      | 鈴木 太郎  | suzuki@univ.ac.jp          | suzuki@univ.ac.jp          | TRUE          |

> **ポイント**: C列とD列は通常同じメールアドレスで問題ありません。  
> E列を `FALSE` にするとそのアカウントのアクセスをブロックできます。

### ステップ 8: アドインのインストール（学生側）

**方法A: 管理者がMicrosoft 365管理センターから全学展開**（推奨）
1. [Microsoft 365管理センター](https://admin.microsoft.com) → **設定 → 統合アプリ**
2. `manifest.xml` をアップロード → 対象ユーザーを選択 → 展開

**方法B: 学生が個別にインストール**
1. Word/Excel/PowerPoint を開く
2. **挿入 → アドイン → 自分のアドイン → カスタムアドインのアップロード**
3. `manifest.xml` を選択

---

## ファイル構成

```
student-progress-addin/
├── manifest.xml          ← Office Add-in マニフェスト（MS 365への登録ファイル）
├── src/
│   ├── taskpane.html     ← アドインのメインUI（学生が見る画面）
│   ├── config.js         ← 設定ファイル（★ここを最初に書き換える）
│   ├── auth.js           ← Microsoft SSO認証モジュール
│   ├── tracker.js        ← 進捗追跡・放置検知
│   ├── ui.js             ← UI更新ヘルパー
│   ├── comment.js        ← コメント・課題生成ロジック
│   ├── commands.html     ← リボンボタン用（変更不要）
│   └── dashboard.html    ← 教員用ダッシュボード
├── gas/
│   ├── Code.gs           ← GASメインスクリプト（Sheetsに貼り付け）
│   └── DashboardHandler.gs ← ダッシュボード用GETハンドラ
├── assets/
│   └── icon-80.svg       ← アドインアイコン
└── README.md
```

---

## よくある質問

**Q: SSOが動かない / ログインプロンプトが出る**  
A: Azure ADのアプリ登録と管理者同意が完了しているか確認してください。  
完了していても初回はポップアップが表示される場合があります（2回目以降は自動）。

**Q: GASから「アクセス権エラー」が出る**  
A: GASのデプロイ設定で「アクセスできるユーザー: 全員（匿名を含む）」になっているか確認してください。

**Q: 名簿にあるのに「登録されていない」と言われる**  
A: E列（registered）が `TRUE` になっているか確認してください。また、D列のMicrosoftアカウントがログインアカウントと一致しているか確認してください。

**Q: 教員ダッシュボードを表示するには？**  
A: `https://YOUR_GITHUB_USERNAME.github.io/student-progress-addin/src/dashboard.html` をブラウザで開き、GAS URLを入力してください。

---

## 技術スタック

| 層 | 技術 |
|----|------|
| フロントエンド | HTML / CSS / JavaScript + Office.js |
| 認証 | Microsoft Entra ID (Azure AD) SSO |
| バックエンド | Google Apps Script |
| データ保存 | Google Sheets |
| AI連携 | Claude API (claude-haiku) |
| ホスティング | GitHub Pages |

---

## ライセンス

MIT License — 大学・教育機関での利用を推奨します。
