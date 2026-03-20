param(
    # Accept a Google Sheets URL or ID.
    [Parameter(Mandatory = $true)]
    [string]$Sheet,

    # Accept the output PowerPoint path.
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    # Accept a category filter. If omitted, the script uses "doukoukai".
    [string]$Category = '',

    # Use the approved v3 template by default.
    [string]$TemplatePath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v4.pptx'
)

# Stop immediately when an error occurs.
$ErrorActionPreference = 'Stop'

function Get-JapaneseString([int[]]$Codes) {
    # Build a Unicode string from code points so this script can stay ASCII-only.
    return [string]::Concat(($Codes | ForEach-Object { [char]$_ }))
}

function Normalize-Key([string]$Text) {
    # Convert full-width spaces and collapse whitespace for header matching.
    if ($null -eq $Text) { return '' }
    $normalized = $Text.Replace([char]0x3000, ' ')
    return ($normalized -replace '\s+', '').Trim()
}

function Parse-Date([string]$Text) {
    # Parse timestamps so duplicate responses can be resolved by newest row.
    if ([string]::IsNullOrWhiteSpace($Text)) { return [datetime]::MinValue }
    try { return [datetime]::Parse($Text) } catch { return [datetime]::MinValue }
}

function Parse-BoothNumber([string]$Text) {
    # Treat an empty booth number as 0.
    if ([string]::IsNullOrWhiteSpace($Text)) { return 0 }

    # Collect the first run of decimal digits, including Unicode decimal digits.
    $match = [regex]::Match($Text, '\p{Nd}+')
    if ($match.Success) {
        $asciiDigits = ''
        foreach ($char in $match.Value.ToCharArray()) {
            $asciiDigits += [string][int][char]::GetNumericValue($char)
        }
        return [int]$asciiDigits
    }

    # Fall back to 0 when no numeric token exists.
    return 0
}

function Resolve-SheetInfo([string]$SheetArg) {
    # Start with the raw input and default gid.
    $id = $SheetArg.Trim()
    $gid = '0'

    # Extract the sheet ID when a full URL is provided.
    if ($id -match 'spreadsheets/d/([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
    }

    # Extract gid when the URL points to a specific worksheet.
    if ($SheetArg -match '[?&]gid=(\d+)') {
        $gid = $matches[1]
    }

    # Reject values that do not look like a Google Sheets ID.
    if (-not ($id -match '^[a-zA-Z0-9_-]{20,}$')) {
        throw "Sheet argument is invalid: $SheetArg"
    }

    # Return a structured object for later use.
    return [PSCustomObject]@{
        Id = $id
        Gid = $gid
    }
}

function Find-Header([hashtable]$HeaderMap, [string[]]$Candidates) {
    # Return the first matching header from the candidate list.
    foreach ($candidate in $Candidates) {
        $key = Normalize-Key $candidate
        if ($HeaderMap.ContainsKey($key)) {
            return $HeaderMap[$key]
        }
    }
    return ''
}

function Get-CellValue($Row, [string]$HeaderName) {
    # Return an empty string when the header is missing.
    if ([string]::IsNullOrWhiteSpace($HeaderName)) { return '' }
    return [string]$Row.$HeaderName
}

function Set-ShapeText($Slide, [string]$ShapeName, [string]$Text) {
    # Set plain text into a named placeholder shape.
    $shape = $Slide.Shapes.Item($ShapeName)
    $shape.TextFrame.TextRange.Text = $Text
}

function Clear-ShapeText($Slide, [string]$ShapeName) {
    # Clear a named placeholder shape.
    Set-ShapeText $Slide $ShapeName ''
}

function Duplicate-Slide($Presentation, $TemplateSlide) {
    # Duplicate the template slide without using the clipboard.
    $range = $TemplateSlide.Duplicate()
    return $range.Item(1)
}

function Fill-GroupSlot($Slide, [int]$SlotIndex, $Entry) {
    # Format the booth number according to the agreed rule.
    $boothText = if ([string]::IsNullOrWhiteSpace($Entry.BoothRaw)) { '0' } else { $Entry.BoothRaw }

    # Keep optional fields empty when the sheet has no value.
    $daysText = if ([string]::IsNullOrWhiteSpace($Entry.Days)) { '' } else { $Entry.Days }
    $snsText = if ([string]::IsNullOrWhiteSpace($Entry.Sns)) { '' } else { $Entry.Sns }
    $prText = if ([string]::IsNullOrWhiteSpace($Entry.Pr)) { '' } else { $Entry.Pr }

    # Fill the agreed placeholders for this card.
    Set-ShapeText $Slide "group${SlotIndex}_booth_box" $boothText
    Set-ShapeText $Slide "group${SlotIndex}_name" $Entry.Name
    Set-ShapeText $Slide "group${SlotIndex}_days" $daysText
    Set-ShapeText $Slide "group${SlotIndex}_pr" $prText
    Set-ShapeText $Slide "group${SlotIndex}_sns" $snsText

    # Keep the image placeholder visible because images are manual for now.
    Set-ShapeText $Slide "group${SlotIndex}_image" 'IMAGE'
}

function Clear-GroupSlot($Slide, [int]$SlotIndex) {
    # Clear unused text placeholders in the empty card.
    Clear-ShapeText $Slide "group${SlotIndex}_booth_box"
    Clear-ShapeText $Slide "group${SlotIndex}_name"
    Clear-ShapeText $Slide "group${SlotIndex}_days"
    Clear-ShapeText $Slide "group${SlotIndex}_pr"
    Clear-ShapeText $Slide "group${SlotIndex}_sns"

    # Leave the image placeholder visible in empty cards as well.
    Set-ShapeText $Slide "group${SlotIndex}_image" 'IMAGE'
}

# Define Japanese strings without relying on file encoding.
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

# Map stable ASCII aliases to the actual Japanese category labels.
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

# Resolve the sheet ID and gid from the user input.
$sheetInfo = Resolve-SheetInfo $Sheet

# Build a temporary CSV path in the local temp directory.
$tempCsv = Join-Path $env:TEMP ("festival_form_{0}_{1}.csv" -f $sheetInfo.Id, $sheetInfo.Gid)

# Prepare export URLs for the target worksheet and the default worksheet.
$urlWithGid = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv&gid=$($sheetInfo.Gid)"
$urlDefault = "https://docs.google.com/spreadsheets/d/$($sheetInfo.Id)/export?format=csv"

try {
    # Try exporting the specific worksheet first.
    Invoke-WebRequest -UseBasicParsing -Uri $urlWithGid -OutFile $tempCsv
} catch {
    # Fall back to the default worksheet export when gid export fails.
    Invoke-WebRequest -UseBasicParsing -Uri $urlDefault -OutFile $tempCsv
}

# Load the CSV as UTF-8 because Google exports in UTF-8.
$rows = Import-Csv -LiteralPath $tempCsv -Encoding UTF8

# Abort if the export returned no data rows.
if (-not $rows -or $rows.Count -eq 0) {
    throw 'The spreadsheet export returned no rows.'
}

# Collect headers from the first imported row.
$headers = @($rows[0].PSObject.Properties.Name)

# Build a normalized header map for flexible matching.
$headerMap = @{}
foreach ($header in $headers) {
    $headerMap[(Normalize-Key $header)] = $header
}

# Match the expected columns and keep positional fallbacks for form sheets.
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

# Stop early when the core columns are missing.
if ([string]::IsNullOrWhiteSpace($hName)) { throw 'Could not find the group name column.' }
if ([string]::IsNullOrWhiteSpace($hCategory)) { throw 'Could not find the category column.' }

# Project the sheet rows into the fields required by the template.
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

# Abort when the selected category has no usable rows.
if (-not $data -or $data.Count -eq 0) {
    throw "No rows were found for category '$Category'."
}

# Keep only the newest response for each group name.
$entries = $data |
    Group-Object -Property Name |
    ForEach-Object {
        $_.Group | Sort-Object -Property Timestamp -Descending | Select-Object -First 1
    }

# Sort exactly as requested: booth number first, then timestamp and name.
$entries = $entries | Sort-Object -Property BoothNo, Timestamp, Name

# Copy the template so the original remains untouched.
Copy-Item -LiteralPath $TemplatePath -Destination $OutputPath -Force

# Initialize COM variables for cleanup.
$powerPoint = $null
$presentation = $null

try {
    # Launch PowerPoint via COM.
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1

    # Open the copied output file for editing.
    $presentation = $powerPoint.Presentations.Open($OutputPath, $false, $false, $false)

    # Use slide 1 as the template that will be duplicated.
    $templateSlide = $presentation.Slides.Item(1)

    # Compute the number of slides needed at 6 groups per slide.
    $pageCount = [math]::Ceiling($entries.Count / 6.0)

    # Duplicate the template for every extra page that is needed.
    for ($pageIndex = 2; $pageIndex -le $pageCount; $pageIndex++) {
        Duplicate-Slide $presentation $templateSlide | Out-Null
    }

    # Fill each slide, six groups at a time.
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

    # Save the completed presentation.
    $presentation.Save()
} finally {
    # Always close COM objects to avoid leaving PowerPoint running.
    if ($presentation -ne $null) { try { $presentation.Close() } catch {} }
    if ($powerPoint -ne $null) { try { $powerPoint.Quit() } catch {} }
}

# Print a small execution summary.
"Done: $OutputPath"
"Category: $Category"
"Count: $($entries.Count)"
"Sort: booth"
"Sheet: $($sheetInfo.Id) (gid=$($sheetInfo.Gid))"
