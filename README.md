# パース精算（静的版）

パース旅行の4家族（W家・C家・H家・T家）支払い精算アプリの静的版です。
公開URL: https://hjm1004.github.io/perth-settlement/

- `index.html` 単一ファイル。GitHub Pages でそのまま公開できます。
- データはGoogleスプレッドシート「パース旅行 支払い精算（3家族）」からCSVエクスポートで読み取ります（認証不要）。表示はイニシャル、シート内は正式名です。
- 書き込みは Apps Script（`apps-script.gs`）経由でシートへ直接追加します。
  デプロイ手順は `SETUP.md` を参照。デプロイURLを `index.html` 先頭の
  `APPS_SCRIPT_URL` に設定するとサイト内入力が有効になり、未設定の間は
  貼り付け用の1行を生成するコピー方式にフォールバックします。
