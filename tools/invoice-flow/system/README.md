# 請求メール処理（シンプル版）— 管理者向けメモ

過去1か月のメールから請求書メールを見つけ、**メールのコピー・添付の格納・分類項目の設定**を行います。
実行前に予定の一覧を表示し、`yes` と入力したときだけ変更します。

## フロー
1. 件名か本文に `Flow.Keyword1`（請求）がある
2. PDF か画像の添付がある（本文に埋め込まれた画像・`MinImageBytes` 未満の画像は除く）
   - ZIP の添付は、中の PDF・画像だけを一時フォルダに取り出して同じように扱う（1つの ZIP につき `MaxZipEntries` 個まで、ZIP は `MaxZipMB` まで。ZIP の中の ZIP は見ない）
   - パスワード付き・開けない・大きすぎる ZIP があるメールは「手作業で確認」として一覧に出し、コピー・格納・分類はしない
3. 本文か、添付の中（Windows 標準の文字認識。PDF は `MaxPdfPages` ページまで）に `Flow.Keyword2`（請求書）がある
4. 請求メール処理
   - メールを `Outlook.CopyRoot` の「`CopyFolderName`」（例：11月分）へコピー（なければフォルダを作る。同じメールがすでにあればコピーしない）
   - 添付（PDF・画像）を `Storage.Root\<YearFolder>\<MonthFolder>` へ保存（同じ中身のファイルがあれば保存しない。同名は `_2` を付ける）
   - コピー元とコピー先に分類項目 `Outlook.MarkCategory` を付ける
   - 月は、請求書に書かれた日付の月（`InvoiceDate` の決め方）。読み取れなければ受信した月

## 処理しないメール
- 分類項目 `MarkCategory` が付いている（処理済み）、`SkipCategories` の分類が付いている
- 件名・本文・添付ファイル名に `Flow.SkipKeywords` の言葉がある
- `Outlook.ExcludeRoots` と `CopyRoot` の中にあるメール（コピーされた控え）

## 設定（`system\config.json`。`config.sample.json` をコピーして作る。Git では管理しない）
- `Outlook.SearchFolderName` … 調べる検索フォルダーの名前。空なら `Folders`（受信トレイ）
- `Outlook.CopyMailbox` … コピー先のあるメールボックス／データファイルの名前（Outlook の左側に出る名前）。空なら、調べるメールボックスと同じ。
  テスト中は、このPCだけにある Outlook データファイル（.pst）の名前を入れると、会社のメールボックスにコピーを作らずに試せる。見つからなければ何もせず終了する
- `Outlook.CopyRoot` … コピー先の親フォルダ（`CopyMailbox` の中の道順）。なければ作る
- `Outlook.MarkOriginal` … しるしの分類項目をコピー元にも付けるか。false ならコピー先にだけ付け、処理済みかどうかはコピー先にあるかで判断する
- `Storage.Root` … 添付の格納先。相対パスは `system` フォルダからの位置

## 結果
`結果` フォルダに、予定・結果の一覧（HTML と CSV）を保存します。
