# Yamaguchi Uni Pamphlet Tool

Google Forms / Google Sheets の回答シートから、学祭パンフ用の PowerPoint をローカルで生成するツールです。

## 必要なもの

- Windows
- Microsoft PowerPoint
- PowerShell
- Python 3
- Google Sheets にアクセスできるネットワーク

## 入っているファイル

- `app.py`
- `launch.bat`
- `run_webapp.ps1`
- `generate_ppt_from_sheet.ps1`
- `templates/`
- `web/`

## 起動方法

`launch.bat` をダブルクリックしてください。

うまく起動しない場合は、PowerShell から次を実行します。

```powershell
powershell -ExecutionPolicy Bypass -File .\run_webapp.ps1
```

起動後、ブラウザで以下を開きます。

```text
http://127.0.0.1:8765
```

## 入力項目

- `Sheet URL / Sheet ID`
- `Category`
- `Output file name`

## 生成結果

生成した `.pptx` は `output/` に保存されます。

## カテゴリ

- `doukoukai`
- `bunkakai`
- `taiikukai`

## 直接実行

必要なら PowerShell から直接生成もできます。

```powershell
powershell -ExecutionPolicy Bypass -File .\generate_ppt_from_sheet.ps1 `
  -Sheet "https://docs.google.com/spreadsheets/d/XXXXXXXXXXXXXXXXXXXXXXXXXXXX/edit?gid=0" `
  -OutputPath ".\output\manual_run.pptx" `
  -Category "doukoukai"
```

## 注意

- このツールはローカル PC 上で PowerPoint COM を使って生成します
- 対象の Google Sheet は CSV エクスポート可能である必要があります
- 画像は自動挿入せず、テンプレートの `IMAGE` プレースホルダを残します
- 将来的に exe 配布へ切り替える想定ですが、現時点ではソース配布です
