param(
    [Parameter(Mandatory = $true)]
    [string]$Sheet,

    [Parameter(Mandatory = $true)]
    [string]$TemplatePath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [string]$Category = '同好会',

    [ValidateSet('timestamp', 'booth')]
    [string]$SortMode = 'timestamp',

    [switch]$NoDedupByName,

    [switch]$NoDuplicateSlots
)

$ErrorActionPreference = 'Stop'

function Clean-Text([string]$s) {
    if ($null -eq $s) { return '' }
    return ($s -replace '[\r\a]', '').Trim()
}

function Normalize-Key([string]$s) {
    if ($null -eq $s) { return '' }
    $x = $s.Replace([char]0x3000, ' ')
    return ($x -replace '\s+', '').Trim()
}

function Parse-Date([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return [datetime]::MinValue }
    try { return [datetime]::Parse($s) } catch { return [datetime]::MinValue }
}

function Parse-BoothNumber([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return [int]::MaxValue }
    $normalized = $s
    $fw = '０１２３４５６７８９'
    $hw = '0123456789'
    for ($i = 0; $i -lt $fw.Length; $i++) {
        $normalized = $normalized.Replace($fw[$i], $hw[$i])
    }
    if ($normalized -match '(\d{1,4})') {
        return [int]$matches[1]
    }
    return [int]::MaxValue
}

function Resolve-SheetInfo([string]$sheetArg) {
    $id = $sheetArg.Trim()
    $gid = '0'

    if ($id -match 'spreadsheets/d/([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
    }
    if ($sheetArg -match '[?&]gid=(\d+)') {
        $gid = $matches[1]
    }

    if (-not ($id -match '^[a-zA-Z0-9_-]{20,}$')) {
        throw "Sheet 引数が不正です: $sheetArg"
    }

    return [PSCustomObject]@{ Id = $id; Gid = $gid }
}

function Find-Header([hashtable]$headerMap, [string[]]$candidates) {
    foreach ($name in $candidates) {
        $k = Normalize-Key $name
        if ($headerMap.ContainsKey($k)) {
            return $headerMap[$k]
        }
    }
    return ''
}

function Get-Value($row, [string]$headerName) {
    if ([string]::IsNullOrWhiteSpace($headerName)) { return '' }
    return [string]$row.$headerName
}

function Set-CellText($table, [int]$row, [int]$col, [string]$text) {
    try {
        $cell = $table.Cell($row, $col)
        $r = $cell.Range
        $r.End = $r.End - 1
        $r.Text = $text
    } catch {
    }
}

function Get-Slots($doc) {
    $slots = @()
    $tableIndex = 0
    foreach ($tbl in $doc.Tables) {
        $tableIndex++
        for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
            for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                try {
                    $txt = Clean-Text ($tbl.Cell($r, $c).Range.Text)
                    if ($txt -match '^[0-9０-９]{1,3}\s*\S+') {
                        $slots += [PSCustomObject]@{
                            Table = $tbl
                            TableIndex = $tableIndex
                            Row = $r
                            Col = $c
                        }
                    }
                } catch {
                }
            }
        }
    }
    return ,$slots
}

$sheetInfo = Resolve-SheetInfo $Sheet
$tempCsv = Join-Path $env:TEMP ("festival_form_{0}_{1}.csv" -f $sheetInfo.Id, $sheetInfo.Gid)
$urlWithGid = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv&gid=$($sheetInfo.Gid)"
$urlDefault = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv"
try {
    Invoke-WebRequest -UseBasicParsing -Uri $urlWithGid -OutFile $tempCsv
} catch {
    Invoke-WebRequest -UseBasicParsing -Uri $urlDefault -OutFile $tempCsv
}

$rows = Import-Csv -LiteralPath $tempCsv -Encoding UTF8
if (-not $rows -or $rows.Count -eq 0) {
    throw 'スプレッドシートにデータがありません。'
}

$headers = @($rows[0].PSObject.Properties.Name)
$headerMap = @{}
foreach ($h in $headers) {
    $headerMap[(Normalize-Key $h)] = $h
}

$hTimestamp = Find-Header $headerMap @('タイムスタンプ')
$hBooth = Find-Header $headerMap @('ブース番号', 'ブースNo', 'ブースNO')
$hName = Find-Header $headerMap @('団体名', 'サークル名', '企画名')
$hCategory = Find-Header $headerMap @('文化会、体育会、同好会のいずれか', 'カテゴリ', 'カテゴリー', '区分')
$hDays = Find-Header $headerMap @('活動曜日', '活動日', '曜日')
$hSns = Find-Header $headerMap @('SNS等情報の掲載', 'SNS', 'SNS情報')
$hPr = Find-Header $headerMap @('PR文', 'PR文 ') 

if ([string]::IsNullOrWhiteSpace($hName)) { throw '団体名列が見つかりませんでした。' }
if ([string]::IsNullOrWhiteSpace($hCategory)) { throw 'カテゴリ列が見つかりませんでした。' }

$data = foreach ($row in $rows) {
    $name = (Get-Value $row $hName).Trim()
    if ([string]::IsNullOrWhiteSpace($name)) { continue }

    $cat = (Get-Value $row $hCategory).Trim()
    if ($cat -ne $Category) { continue }

    $timestamp = Parse-Date (Get-Value $row $hTimestamp)
    $boothRaw = (Get-Value $row $hBooth).Trim()
    $days = (Get-Value $row $hDays).Trim()
    $days = $days -replace '[,、]\s*', '・'
    $sns = (Get-Value $row $hSns).Trim()
    $pr = (Get-Value $row $hPr).Trim()

    [PSCustomObject]@{
        Name = $name
        Category = $cat
        Timestamp = $timestamp
        BoothRaw = $boothRaw
        BoothNo = Parse-BoothNumber $boothRaw
        Days = $days
        Sns = $sns
        Pr = $pr
    }
}

if (-not $data -or $data.Count -eq 0) {
    throw "カテゴリ '$Category' のデータが見つかりませんでした。"
}

if ($NoDedupByName) {
    $entries = $data
} else {
    $entries = $data |
        Group-Object -Property Name |
        ForEach-Object {
            $_.Group | Sort-Object -Property Timestamp -Descending | Select-Object -First 1
        }
}

if ($SortMode -eq 'booth') {
    $entries = $entries | Sort-Object -Property BoothNo, Timestamp, Name
} else {
    $entries = $entries | Sort-Object -Property Timestamp, Name
}

Copy-Item -LiteralPath $TemplatePath -Destination $OutputPath -Force

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $doc = $word.Documents.Open($OutputPath)

    $slots = Get-Slots $doc
    if ($slots.Count -eq 0) {
        throw '差し込み枠が見つかりませんでした。'
    }

    if (-not $NoDuplicateSlots) {
        while ($slots.Count -lt $entries.Count) {
            $last = $doc.Tables[$doc.Tables.Count]
            $insert = $doc.Range($last.Range.End, $last.Range.End)
            $insert.InsertParagraphAfter()
            $insert.Collapse(0)
            $last.Range.Copy() | Out-Null
            $insert.Paste() | Out-Null
            $slots = Get-Slots $doc
        }
    }

    $slots = $slots | Sort-Object -Property TableIndex, Row, Col

    for ($i = 0; $i -lt $slots.Count; $i++) {
        $slot = $slots[$i]
        $tbl = $slot.Table
        $r = $slot.Row
        $c = $slot.Col

        if ($i -lt $entries.Count) {
            $e = $entries[$i]

            $boothText = if ([string]::IsNullOrWhiteSpace($e.BoothRaw)) { '未定' } else { $e.BoothRaw }
            $title = "$boothText$($e.Name)"
            $activity = if ([string]::IsNullOrWhiteSpace($e.Days)) { '未定' } else { $e.Days }

            $snsLine = if ([string]::IsNullOrWhiteSpace($e.Sns)) { '' } else { $e.Sns }
            $prLine = if ([string]::IsNullOrWhiteSpace($e.Pr)) { '' } else { $e.Pr }
            $detail = ($snsLine, $prLine | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join "`r"

            Set-CellText $tbl $r $c $title
            Set-CellText $tbl $r ($c + 1) $activity
            Set-CellText $tbl ($r + 1) $c $detail
        } else {
            Set-CellText $tbl $r $c ''
            Set-CellText $tbl $r ($c + 1) ''
            Set-CellText $tbl ($r + 1) $c ''
        }
    }

    $doc.Save()
} finally {
    if ($doc -ne $null) { $doc.Close($false) }
    if ($word -ne $null) { $word.Quit() }
}

"完了: $OutputPath"
"カテゴリ: $Category"
"件数: $($entries.Count)"
"枠数: $($slots.Count)"
"並び順: $SortMode"
"Sheet: $($sheetInfo.Id) (gid=$($sheetInfo.Gid))"
