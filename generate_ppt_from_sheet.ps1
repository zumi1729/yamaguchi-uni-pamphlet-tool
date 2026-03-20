param(
    # Google Sheets の URL または ID を受け取る。
    [Parameter(Mandatory = $true)]
    [string]$Sheet,

    # 出力する PowerPoint のパスを受け取る。
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    # カテゴリ絞り込みを受け取る。省略時は "doukoukai" を使う。
    [string]$Category = '',

    # 呼び出し側が指定しない場合は、このスクリプト基準でテンプレートを解決する。
    [string]$TemplatePath = ''
)

# エラーが起きたら即座に停止する。
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($TemplatePath)) {
    $TemplatePath = Join-Path $PSScriptRoot 'templates\pamphlet_template_a4_portrait_6up_v4.pptx'
}

function Get-JapaneseString([int[]]$Codes) {
    # コードポイント配列から Unicode 文字列を組み立てる。
    return [string]::Concat(($Codes | ForEach-Object { [char]$_ }))
}

function Normalize-Key([string]$Text) {
    # 見出し照合のために全角空白を半角化し、空白を詰める。
    if ($null -eq $Text) { return '' }
    $normalized = $Text.Replace([char]0x3000, ' ')
    return ($normalized -replace '\s+', '').Trim()
}

function Parse-Date([string]$Text) {
    # 重複回答の比較に使うため、タイムスタンプを日時として解釈する。
    if ([string]::IsNullOrWhiteSpace($Text)) { return [datetime]::MinValue }
    try { return [datetime]::Parse($Text) } catch { return [datetime]::MinValue }
}

function Parse-BoothNumber([string]$Text) {
    # ブース番号が空なら 0 として扱う。
    if ([string]::IsNullOrWhiteSpace($Text)) { return 0 }

    # Unicode の数字も含め、最初に現れる連続数字を取り出す。
    $match = [regex]::Match($Text, '\p{Nd}+')
    if ($match.Success) {
        $asciiDigits = ''
        foreach ($char in $match.Value.ToCharArray()) {
            $asciiDigits += [string][int][char]::GetNumericValue($char)
        }
        return [int]$asciiDigits
    }

    # 数字が見つからない場合は 0 を返す。
    return 0
}

function Resolve-SheetInfo([string]$SheetArg) {
    # 生の入力値と既定 gid から開始する。
    $id = $SheetArg.Trim()
    $gid = '0'

    # フル URL が渡された場合は sheet ID を抽出する。
    if ($id -match 'spreadsheets/d/([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
    }

    # 特定シートを指す URL の場合は gid を抽出する。
    if ($SheetArg -match '[?&]gid=(\d+)') {
        $gid = $matches[1]
    }

    # Google Sheets ID に見えない値は拒否する。
    if (-not ($id -match '^[a-zA-Z0-9_-]{20,}$')) {
        throw "Sheet argument is invalid: $SheetArg"
    }

    # 後続処理で使いやすい形で返す。
    return [PSCustomObject]@{
        Id = $id
        Gid = $gid
    }
}

function Find-Header([hashtable]$HeaderMap, [string[]]$Candidates) {
    # 候補の中から最初に一致した見出しを返す。
    foreach ($candidate in $Candidates) {
        $key = Normalize-Key $candidate
        if ($HeaderMap.ContainsKey($key)) {
            return $HeaderMap[$key]
        }
    }
    return ''
}

function Get-CellValue($Row, [string]$HeaderName) {
    # 見出しが無い場合は空文字を返す。
    if ([string]::IsNullOrWhiteSpace($HeaderName)) { return '' }
    return [string]$Row.$HeaderName
}

function Set-ShapeText($Slide, [string]$ShapeName, [string]$Text) {
    # 指定名のプレースホルダ図形にテキストを設定する。
    $shape = $Slide.Shapes.Item($ShapeName)
    $shape.TextFrame.TextRange.Text = $Text
}

function Clear-ShapeText($Slide, [string]$ShapeName) {
    # 指定名のプレースホルダ図形を空にする。
    Set-ShapeText $Slide $ShapeName ''
}

function Duplicate-Slide($Presentation, $TemplateSlide) {
    # クリップボードを使わずにテンプレートスライドを複製する。
    $range = $TemplateSlide.Duplicate()
    return $range.Item(1)
}

function Fill-GroupSlot($Slide, [int]$SlotIndex, $Entry) {
    # 取り決めどおりにブース番号を表示用へ整形する。
    $boothText = if ([string]::IsNullOrWhiteSpace($Entry.BoothRaw)) { '0' } else { $Entry.BoothRaw }

    # 任意項目は値が無ければ空欄のままにする。
    $daysText = if ([string]::IsNullOrWhiteSpace($Entry.Days)) { '' } else { $Entry.Days }
    $snsText = if ([string]::IsNullOrWhiteSpace($Entry.Sns)) { '' } else { $Entry.Sns }
    $prText = if ([string]::IsNullOrWhiteSpace($Entry.Pr)) { '' } else { $Entry.Pr }

    # このカードの各プレースホルダに値を流し込む。
    Set-ShapeText $Slide "group${SlotIndex}_booth_box" $boothText
    Set-ShapeText $Slide "group${SlotIndex}_name" $Entry.Name
    Set-ShapeText $Slide "group${SlotIndex}_days" $daysText
    Set-ShapeText $Slide "group${SlotIndex}_pr" $prText
    Set-ShapeText $Slide "group${SlotIndex}_sns" $snsText

    # 画像は手作業前提なのでプレースホルダは残す。
    Set-ShapeText $Slide "group${SlotIndex}_image" 'IMAGE'
}

function Clear-GroupSlot($Slide, [int]$SlotIndex) {
    # 未使用カードのテキスト欄を空にする。
    Clear-ShapeText $Slide "group${SlotIndex}_booth_box"
    Clear-ShapeText $Slide "group${SlotIndex}_name"
    Clear-ShapeText $Slide "group${SlotIndex}_days"
    Clear-ShapeText $Slide "group${SlotIndex}_pr"
    Clear-ShapeText $Slide "group${SlotIndex}_sns"

    # 空カードでも画像プレースホルダは残す。
    Set-ShapeText $Slide "group${SlotIndex}_image" 'IMAGE'
}

# ファイルの文字コードに依存しないよう、日本語文字列をコードポイントで定義する。
$defaultCategory = Get-JapaneseString @(21516,22909,20250)
$headerTimestamp = Get-JapaneseString @(12479,12452,12512,12473,12479,12531,12503,12503)
$headerBooth = Get-JapaneseString @(12502,12540,12473,30058)
$headerName = Get-JapaneseString @(22243,20307,21517)
$headerCategory = Get-JapaneseString @(25991,21270,20250,12289,20307,32946,20250,12289,21516,22909,20250,12398,12356,12378,12428,12363)
$headerDays = Get-JapaneseString @(27963,21205,26332,26085)
$headerSns = 'SNS' + (Get-JapaneseString @(31561,24773,22577,12398,25522,36617))
$headerPr = 'PR' + (Get-JapaneseString @(25991))
$jpComma = Get-JapaneseString @(12289)
$jpMiddleDot = Get-JapaneseString @(12539)

# 安定した ASCII エイリアスを実際の日本語カテゴリ名へ変換する。
$cultureCategory = Get-JapaneseString @(25991,21270,20250)
$sportsCategory = Get-JapaneseString @(20307,32946,20250)
$categoryKey = ''
if ($null -ne $Category) {
    $categoryKey = $Category.Trim().ToLowerInvariant()
}

switch ($categoryKey) {
    '' { $Category = $defaultCategory }
    'doukoukai' { $Category = $defaultCategory }
    'bunkakai' { $Category = $cultureCategory }
    'taiikukai' { $Category = $sportsCategory }
    default { }
}

# ユーザー入力から sheet ID と gid を解決する。
$sheetInfo = Resolve-SheetInfo $Sheet

# 一時 CSV の保存先をテンポラリ配下に作る。
$tempCsv = Join-Path $env:TEMP ("festival_form_{0}_{1}.csv" -f $sheetInfo.Id, $sheetInfo.Gid)

# 対象 worksheet 用と既定 worksheet 用の export URL を組み立てる。
$urlWithGid = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv&gid=$($sheetInfo.Gid)"
$urlDefault = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv"

try {
    # まず gid 指定付きで対象 worksheet の export を試す。
    Invoke-WebRequest -UseBasicParsing -Uri $urlWithGid -OutFile $tempCsv
} catch {
    # gid 指定 export が失敗したら既定 worksheet へフォールバックする。
    Invoke-WebRequest -UseBasicParsing -Uri $urlDefault -OutFile $tempCsv
}

# Google の CSV export は UTF-8 なので UTF-8 として読み込む。
$rows = Import-Csv -LiteralPath $tempCsv -Encoding UTF8

# データ行が 1 件も無ければ中断する。
if (-not $rows -or $rows.Count -eq 0) {
    throw 'The spreadsheet export returned no rows.'
}

# 先頭行から見出し一覧を取得する。
$headers = @($rows[0].PSObject.Properties.Name)

# 柔軟に照合できるよう正規化済みの見出しマップを作る。
$headerMap = @{}
foreach ($header in $headers) {
    $headerMap[(Normalize-Key $header)] = $header
}

# 想定列を見つけ、必要ならフォーム回答シート想定の列位置へフォールバックする。
$hTimestamp = Find-Header $headerMap @($headerTimestamp)
$hBooth = Find-Header $headerMap @($headerBooth)
$hName = Find-Header $headerMap @($headerName)
$hCategory = Find-Header $headerMap @($headerCategory)
$hDays = Find-Header $headerMap @($headerDays)
$hSns = Find-Header $headerMap @($headerSns, 'SNS')
$hPr = Find-Header $headerMap @($headerPr)

if ([string]::IsNullOrWhiteSpace($hTimestamp) -and $headers.Count -ge 1) { $hTimestamp = $headers[0] }
if ([string]::IsNullOrWhiteSpace($hBooth) -and $headers.Count -ge 2) { $hBooth = $headers[1] }
if ([string]::IsNullOrWhiteSpace($hName) -and $headers.Count -ge 3) { $hName = $headers[2] }
if ([string]::IsNullOrWhiteSpace($hCategory) -and $headers.Count -ge 4) { $hCategory = $headers[3] }
if ([string]::IsNullOrWhiteSpace($hDays) -and $headers.Count -ge 5) { $hDays = $headers[4] }
if ([string]::IsNullOrWhiteSpace($hSns) -and $headers.Count -ge 9) { $hSns = $headers[8] }
if ([string]::IsNullOrWhiteSpace($hPr) -and $headers.Count -ge 10) { $hPr = $headers[9] }

# 必須列が無ければ早めに停止する。
if ([string]::IsNullOrWhiteSpace($hName)) { throw 'Could not find the group name column.' }
if ([string]::IsNullOrWhiteSpace($hCategory)) { throw 'Could not find the category column.' }

# シート行をテンプレート投入用のデータへ整形する。
$data = foreach ($row in $rows) {
    $name = (Get-CellValue $row $hName).Trim()
    if ([string]::IsNullOrWhiteSpace($name)) { continue }

    $categoryValue = (Get-CellValue $row $hCategory).Trim()
    if ($categoryValue -ne $Category) { continue }

    $timestamp = Parse-Date (Get-CellValue $row $hTimestamp)
    $boothRaw = (Get-CellValue $row $hBooth).Trim()
    $days = (Get-CellValue $row $hDays).Trim()
    $days = $days -replace ("[{0}{1}]\s*" -f [regex]::Escape(','), [regex]::Escape($jpComma)), $jpMiddleDot
    $sns = (Get-CellValue $row $hSns).Trim()
    $pr = (Get-CellValue $row $hPr).Trim()

    [PSCustomObject]@{
        Name = $name
        Category = $categoryValue
        Timestamp = $timestamp
        BoothRaw = $boothRaw
        BoothNo = Parse-BoothNumber $boothRaw
        Days = $days
        Sns = $sns
        Pr = $pr
    }
}

# 指定カテゴリに使える行が無ければ中断する。
if (-not $data -or $data.Count -eq 0) {
    throw "No rows were found for category '$Category'."
}

# 団体名ごとに最新回答だけを残す。
$entries = $data |
    Group-Object -Property Name |
    ForEach-Object {
        $_.Group | Sort-Object -Property Timestamp -Descending | Select-Object -First 1
    }

# 指示どおり、ブース番号優先で並べ、その後に時刻と名称で整列する。
$entries = $entries | Sort-Object -Property BoothNo, Timestamp, Name

# 元テンプレートを汚さないよう、出力先へコピーしてから編集する。
Copy-Item -LiteralPath $TemplatePath -Destination $OutputPath -Force

# cleanup 用に COM 変数を初期化する。
$powerPoint = $null
$presentation = $null

try {
    # COM 経由で PowerPoint を起動する。
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1

    # コピーした出力ファイルを編集用に開く。
    $presentation = $powerPoint.Presentations.Open($OutputPath, $false, $false, $false)

    # 1 枚目を複製元テンプレートとして使う。
    $templateSlide = $presentation.Slides.Item(1)

    # 1 スライド 6 団体として必要スライド数を計算する。
    $pageCount = [math]::Ceiling($entries.Count / 6.0)

    # 必要な追加ページ分だけテンプレートを複製する。
    for ($pageIndex = 2; $pageIndex -le $pageCount; $pageIndex++) {
        Duplicate-Slide $presentation $templateSlide | Out-Null
    }

    # 各スライドへ 6 団体ずつ流し込む。
    for ($pageIndex = 0; $pageIndex -lt $pageCount; $pageIndex++) {
        $slide = $presentation.Slides.Item($pageIndex + 1)

        for ($slotIndex = 1; $slotIndex -le 6; $slotIndex++) {
            $entryIndex = ($pageIndex * 6) + ($slotIndex - 1)

            if ($entryIndex -lt $entries.Count) {
                Fill-GroupSlot $slide $slotIndex $entries[$entryIndex]
            } else {
                Clear-GroupSlot $slide $slotIndex
            }
        }
    }

    # 完成したプレゼンテーションを保存する。
    $presentation.Save()
} finally {
    # PowerPoint が残らないよう COM オブジェクトは必ず閉じる。
    if ($presentation -ne $null) { try { $presentation.Close() } catch {} }
    if ($powerPoint -ne $null) { try { $powerPoint.Quit() } catch {} }
}

# 実行結果の要約を出力する。
"Done: $OutputPath"
"Category: $Category"
"Count: $($entries.Count)"
"Sort: booth"
"Sheet: $($sheetInfo.Id) (gid=$($sheetInfo.Gid))"
