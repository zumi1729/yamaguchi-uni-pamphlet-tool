# Festival Pamphlet Tool

Google Forms / Google Sheets の回答シートから、学祭パンフ用の PowerPoint を自動生成するローカルツールです。

現在の構成は `PowerPoint テンプレート + PowerShell 生成スクリプト + ローカル Web UI` です。

## What This Tool Does

- Google Sheets の URL か ID を受け取る
- 指定カテゴリの団体だけを抽出する
- 同一団体の重複回答は最新タイムスタンプを採用する
- ブース番号未入力は `0` として扱う
- ブース番号順で並べる
- 1 ページ 6 団体の PowerPoint を生成する
- 画像は自動差し込みせず、`IMAGE` プレースホルダを残す

## Current Template

正式テンプレートはこれです。

- [pamphlet_template_a4_portrait_6up_v4.pptx](C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v4.pptx)

仕様:

- A4 縦
- 1 ページ 6 団体
- 各カードに以下を差し込む
  - ブース番号
  - 団体名
  - 活動曜日
  - PR 文
  - SNS
  - 画像プレースホルダ

## Main Files

- [generate_ppt_from_sheet.ps1](C:\Users\winni\festival-pamphlet-tool\generate_ppt_from_sheet.ps1)
  - Google Sheets から PowerPoint を生成する本体
- [app.py](C:\Users\winni\festival-pamphlet-tool\app.py)
  - ローカル Web サーバー
- [run_webapp.ps1](C:\Users\winni\festival-pamphlet-tool\run_webapp.ps1)
  - Web UI 起動用
- [web](C:\Users\winni\festival-pamphlet-tool\web)
  - Web UI の静的ファイル
- [output](C:\Users\winni\festival-pamphlet-tool\output)
  - 生成した `.pptx` の保存先

## Requirements

- Windows
- Microsoft PowerPoint
- PowerShell 5 以上
- Python 3.12 以上
- Google Sheets が CSV エクスポート可能であること

## Web UI Usage

起動:

```powershell
powershell -ExecutionPolicy Bypass -File C:\Users\winni\festival-pamphlet-tool\run_webapp.ps1
```

ブラウザで開く:

```text
http://127.0.0.1:8765
```

入力項目:

- `Sheet URL / Sheet ID`
- `Category`
- `Output file name`

生成結果はこのフォルダに保存されます。

- [output](C:\Users\winni\festival-pamphlet-tool\output)

## PowerShell Usage

直接スクリプトを叩く場合:

```powershell
powershell -ExecutionPolicy Bypass -File C:\Users\winni\festival-pamphlet-tool\generate_ppt_from_sheet.ps1 `
  -Sheet "https://docs.google.com/spreadsheets/d/1mHRXdXyUG2TctxXT-OSnhJUvuttu1FYFllbIJow9j2E/edit?usp=sharing" `
  -OutputPath "C:\Users\winni\festival-pamphlet-tool\output\manual_run.pptx" `
  -Category "doukoukai"
```

使えるカテゴリ値:

- `doukoukai`
- `bunkakai`
- `taiikukai`

`-Category` を省略すると `doukoukai` 扱いになります。

## Data Assumptions

シートは Google Forms 回答シートを前提にしています。

主に使う列:

- タイムスタンプ
- ブース番号
- 団体名
- 文化会、体育会、同好会のいずれか
- 活動曜日
- SNS 等情報
- PR 文

列名に少し揺れがあっても吸収するようにしています。  
それでも見つからない場合は、フォーム回答シートの典型的な列順を fallback として使います。

## Current Behavior

- 並び順は `ブース番号順`
- 同一団体名は `最新回答を採用`
- ブース番号未入力は `0`
- SNS が空なら空欄
- 画像は手作業前提

## Notes

- Web UI は今のところ「まず使えること」を優先した最小構成です
- 認証は入っていません
- ローカル環境で PowerPoint COM を使って生成しています
- 共有用の本格 Web アプリにはまだしていません

## Related Utility Scripts

今の運用では必須ではないですが、テンプレート調整用に残してあるスクリプトです。

- [create_ppt_template.ps1](C:\Users\winni\festival-pamphlet-tool\create_ppt_template.ps1)
- [sync_card_layout.ps1](C:\Users\winni\festival-pamphlet-tool\sync_card_layout.ps1)
- [fix_days_layout.ps1](C:\Users\winni\festival-pamphlet-tool\fix_days_layout.ps1)
