# 先生用 提出ダッシュボード

提出ログ（Google スプレッドシート）を読み、提出者数と学生の回答を設問ごとに一覧する、先生だけが開ける Google Apps Script のウェブアプリです。学生の回答はこのリポジトリには入りません。

- `dashboard.html`：画面（ここを直す）
- `build.py`：`python3 build.py dashboard.html Code.gs` で `Code.gs` を作る
- `Code.gs`：Apps Script に貼る1ファイル

## デプロイ

1. 提出受付とは別の Apps Script プロジェクトを作り、`Code.gs` を貼る。
2. 「デプロイ → 新しいデプロイ → ウェブアプリ」。次のユーザーとして実行：**自分**、アクセスできるユーザー：**自分のみ**。
3. 表示された URL を先生だけがブックマークして使う。
