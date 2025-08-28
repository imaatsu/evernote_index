# Evernote ENEX → Google Sheets インデクサ

このプロジェクトは、Google ドライブ上の ENEX ファイルを Google Apps Script (GAS) で読み込み、スプレッドシートにノートのインデックスを作成するシンプルなスクリプトです。

## 手順（4ステップ）

1. Evernoteで対象ノート（またはノートブック）をENEXでエクスポート（人が実施）
2. ENEXをGoogle Driveにアップロード（人が実施）
3. Apps Script プロジェクトを作成し、`Code.gs` をコピー。スクリプトプロパティ `ENEX_FILE_ID` にDrive上のENEXのファイルIDを設定
4. GASの関数 `parseEnexToSheet` を実行すると、スプレッドシートにインデックスが作成されます（メニュー「Evernote」→「Parse ENEX to Sheet」からも実行可能）

## スクリプトの動作

- スクリプトプロパティ `ENEX_FILE_ID` から Drive ファイルIDを読み込みます。
- ENEX（XML）を `XmlService` で解析し、以下の列で「Evernote Index」シートに出力します：
  - Title, Created, Updated, Tags, Source URL, GUID
- シートが存在しなければ作成し、既存の内容は毎回クリアします。

## ENEX のファイルIDの確認方法

- Drive で ENEX ファイルのリンクを取得し、そのURL から `.../d/<この部分がファイルID>/view` をコピーします。

## スクリプトプロパティの設定方法

- Apps Script エディタを開く
-（新エディタ）歯車アイコンの「プロジェクトの設定」→「スクリプト プロパティ」→ `ENEX_FILE_ID` を追加
-（旧エディタ）「ファイル」→「プロジェクトのプロパティ」→「スクリプトのプロパティ」→ `ENEX_FILE_ID` を追加

## 実行方法

- スプレッドシートにバインドしている場合：メニュー「Evernote」→「Parse ENEX to Sheet」または関数 `parseEnexToSheet` を直接実行
- スタンドアロンの場合：関数 `parseEnexToSheet` を実行すると、新規/既存のスプレッドシート「Evernote Index」に書き込みます

## 権限について

- 初回実行時に Drive（`DriveApp`）とスプレッドシート（`SpreadsheetApp`）へのアクセス許可を求められます。認可してください。

## 注意

- 大きな ENEX では Apps Script のメモリ/実行時間制限に達することがあります。その場合は ENEX を分割して実行してください。
- ノート本文（ENML）はインデックス化していません。必要に応じて拡張可能です。

