# Yamaguchi Uni Pamphlet Tool

Google Forms / Google Sheets の回答シートから、学祭パンフレット用の PowerPoint をローカルで生成するツールです。

## 前提環境

- Windows
- Microsoft PowerPoint
- PowerShell
- Python 3
- Google Sheets を CSV エクスポートできる共有設定にしていること

## ファイル構成

- `app.py`: ローカル Web サーバー
- `generate_ppt_from_sheet.ps1`: Google Sheets から PowerPoint を生成する本体スクリプト
- `run_webapp.ps1`: Web アプリ起動スクリプト
- `launch.bat`: 起動用バッチ
- `templates/`: 利用可能な PowerPoint テンプレート置き場
- `web/`: フロントエンド
- `output/`: 生成結果の出力先

## 起動方法

1. `launch.bat` をダブルクリックします。
2. うまく起動しない場合は PowerShell で次を実行します。

```powershell
powershell -ExecutionPolicy Bypass -File .\run_webapp.ps1
```

3. ブラウザで `http://127.0.0.1:8765` を開きます。

## Web 画面の入力項目

- `Sheet URL / Sheet ID`: Google Sheets の URL またはシート ID
- `Category`: `doukoukai`、`bunkakai`、`taiikukai` のいずれか
- `Template`: `templates/` フォルダ内の `.pptx` テンプレート
- `Output file name`: 出力する `.pptx` のファイル名

生成したファイルは `output/` に保存されます。

## このツールの動作仕様

1. Google Sheets を CSV として取得します。
2. 指定カテゴリの行だけを抽出します。
3. 同じ団体名が複数ある場合は、タイムスタンプが最新の回答だけを残します。
4. ブース番号、タイムスタンプ、団体名の順で並べます。
5. テンプレートの 1 枚目を複製しながら、1 スライドあたり 6 団体ずつ流し込みます。
6. テキストは PowerPoint の図形名を使って差し込みます。

画像は自動挿入していません。`groupX_image` の図形には `IMAGE` という文字を入れたまま残します。

## テンプレート仕様

このツールは、PowerPoint の図形名で差し込み先を特定します。座標や見た目ではなく、各図形に付いている名前が一致している必要があります。

図形名の参照は [`generate_ppt_from_sheet.ps1`](./generate_ppt_from_sheet.ps1) の `Set-ShapeText` と `Fill-GroupSlot` で行っています。

1 スライドに 6 枠ある前提です。各枠には次の図形名が必要です。

- `group1_booth_box`
- `group1_name`
- `group1_days`
- `group1_pr`
- `group1_sns`
- `group1_image`
これが１～６まで。

各図形に入る値は次のとおりです。

- `booth_box`: ブース番号
- `name`: 団体名
- `days`: 活動日
- `pr`: PR 文
- `sns`: SNS・連絡先
- `image`: 常に `IMAGE`

## 図形名の確認方法

PowerPoint でテンプレートを開いて、選択ウィンドウから確認します。

1. テンプレートの `.pptx` を PowerPoint で開きます。
2. `ホーム` または `図形の書式` タブの `選択` を開きます。
3. `選択ウィンドウ` を表示します。
4. 右側に出る図形一覧の名前が、このツールが参照する図形名です。
5. その一覧上で図形名を直接変更できます。

図形の中に表示されている文字列と、図形名は別です。スクリプトが見ているのは図形名です。

## 新しいテンプレートを作る手順

1. 既存テンプレートをコピーしてベースにします。
2. スライド 1 枚目を編集して、見た目を作ります。
3. 6 枠ぶんのテキストボックスや図形に、必要な図形名を付けます。
4. 不要な図形名変更を避けます。既存テンプレートからの複製が安全です。
5. `.pptx` として `templates/` フォルダに保存します。
6. Web 画面を開き直すと、テンプレート選択欄に追加されます。

安全な作り方は、既存テンプレートのレイアウトだけを変えて、図形名は維持することです。図形を作り直す場合は、選択ウィンドウで必ず名前を付け直してください。

## 新しいテンプレートを作るときの注意

- 1 枚目が複製元になります。2 枚目以降は 1 枚目のコピーです。
- 1 スライド 6 団体の前提を変える場合は、スクリプト側の修正も必要です。
- 図形名が 1 つでも一致しないと、その図形への差し込みで失敗します。
- `groupX_image` は画像の自動挿入には使っていません。画像置き場の目印です。
- テキストボックス以外の図形でも、`TextFrame.TextRange.Text` を持っていれば差し込み対象にできます。

## テンプレートを増やす方法

`templates/` フォルダに `.pptx` を追加するだけです。Web アプリは起動時に `templates/` 内の `.pptx` を列挙し、生成時に選べるようにします。

## 直接実行

PowerShell から直接スクリプトを実行することもできます。

```powershell
powershell -ExecutionPolicy Bypass -File .\generate_ppt_from_sheet.ps1 `
  -Sheet "https://docs.google.com/spreadsheets/d/XXXXXXXXXXXXXXXXXXXXXXXXXXXX/edit?gid=0" `
  -OutputPath ".\output\manual_run.pptx" `
  -Category "doukoukai" `
  -TemplatePath ".\templates\pamphlet_template_a4_portrait_6up_v4.pptx"
```

## 注意

- このツールはローカル PC 上で PowerPoint COM を使って生成します。
- 対象の Google Sheets は、リンクを知っている人が閲覧できる状態にしておく必要があります。
- Google Sheets の列名は、スクリプトが想定している項目名に対応している必要があります。
- 画像は自動挿入しません。
- 将来的に exe 配布へ切り替える想定ですが、現時点ではソース配布です。
