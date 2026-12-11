# 中継サーバーの設置手順（Cloudflare Workers・無料）

使う人にAPIキーを入力させないため、会社の OpenAI API キーを中継サーバーに置きます。
所要時間は約10分です。キーは Cloudflare の画面にだけ入力し、サイトやGitHubには入れません。

## 1. Cloudflare のアカウントを作る
1. https://dash.cloudflare.com/sign-up を開き、メールアドレスとパスワードで登録（無料。カード登録は不要）
2. メールの確認リンクを押す。プランの案内が出ても **Free** のまま進める

## 2. Worker を作る
1. 左のメニュー「Workers & Pages」→「Create」→「Create Worker」
2. 名前を `ategami-proxy` にして「Deploy」
3. 「Edit code」を開き、中身をすべて消して、このフォルダの `worker.js` の内容を貼り付ける
4. 右上の「Deploy」を押す

## 3. APIキーなどを登録する
Worker の「Settings」→「Variables and Secrets」で次を追加し、保存（Deploy）します。

| 種類 | 名前 | 値 |
|---|---|---|
| **Secret** | `OPENAI_API_KEY` | 会社の OpenAI API キー（`sk-...`） |
| Text（任意） | `OPENAI_MODEL` | 使うモデル名（未設定なら `gpt-5`） |
| Text（任意） | `ALLOWED_ORIGINS` | サイトのURL（未設定なら `https://hurricanemino730-crypto.github.io`） |

## 4. サイトにURLを設定する
1. Worker の画面に表示されるURL（`https://ategami-proxy.○○○.workers.dev`）をコピー
2. リポジトリの `config.js` を開き、`window.ATEGAMI_PROXY_URL = "コピーしたURL";` に書き換えて保存（Commit）
3. 1〜2分後にサイトを開く（Cmd+Shift+R）。キー入力欄が消えていれば完了です
4. 「接続テスト」を押して「② API呼び出し OK」になることを確認

## 5. 費用の使いすぎを防ぐ
OpenAI の管理画面（Settings → Limits など）で、月額の利用上限を設定してください。
キーを差し替えたいときは、Worker の Secret を更新するだけで、サイトの修正は不要です。
