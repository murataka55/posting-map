# ポスティング記録マップ

地図上の建物をタップして、ポスティング（チラシ配布）の記録をつけるWebアプリです。

- 画面：`index.html`（GitHub Pages で公開）
- データ：Google スプレッドシート（`gas/Code.gs` を Apps Script として設置）
- 地図：国土地理院 最適化ベクトルタイル（MapLibre GL JS）

## 設置手順

1. 新しいスプレッドシートを作り「拡張機能 > Apps Script」に `gas/Code.gs` を貼り付ける
2. 「プロジェクトの設定 > スクリプト プロパティ」に次の2つを追加
   - `PASSCODE`：メンバー用の合言葉
   - `ADMIN_PASSCODE`：管理者用の合言葉（建物の割り当てができる）
3. 「デプロイ > 新しいデプロイ > ウェブアプリ」
   - 実行するユーザー：自分
   - アクセスできるユーザー：全員
4. 発行された `/exec` のURLを `index.html` の `GAS_URL` に貼り付けて push

## 注意

このリポジトリは公開されています。合言葉はコードに書かず、スクリプトプロパティにだけ保存してください。

地図データ出典：[国土地理院](https://maps.gsi.go.jp/development/ichiran.html)
