param(
    [string]$InputPath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v3.pptx',
    [string]$OutputPath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v4.pptx'
)

$ErrorActionPreference = 'Stop'

function Get-ShapeIfExists($Slide, [string]$Name) {
    try {
        return $Slide.Shapes.Item($Name)
    } catch {
        return $null
    }
}

function Copy-RelativeShape($Slide, $SourceShape, $SourceCard, $TargetCard, [string]$NewName) {
    $dx = $SourceShape.Left - $SourceCard.Left
    $dy = $SourceShape.Top - $SourceCard.Top

    $duplicate = $SourceShape.Duplicate().Item(1)
    $duplicate.Name = $NewName
    $duplicate.Left = $TargetCard.Left + $dx
    $duplicate.Top = $TargetCard.Top + $dy
    $duplicate.Width = $SourceShape.Width
    $duplicate.Height = $SourceShape.Height
    return $duplicate
}

Copy-Item -LiteralPath $InputPath -Destination $OutputPath -Force

$powerPoint = $null
$presentation = $null

try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1
    $presentation = $powerPoint.Presentations.Open($OutputPath, $false, $false, $false)
    $slide = $presentation.Slides.Item(1)

    $sourceCard = $slide.Shapes.Item('group1_card')
    $sourceDays = $slide.Shapes.Item('group1_days')
    $sourceName = $slide.Shapes.Item('group1_name')
    $sourceDaysBg = $slide.Shapes.Item('Rectangle 58')
    $sourceDaysBg.Name = 'group1_days_bg'

    # Match the days text color to the group name color on the source card.
    $sourceDays.TextFrame.TextRange.Font.Color.RGB = $sourceName.TextFrame.TextRange.Font.Color.RGB

    foreach ($i in 2..6) {
        $targetCard = $slide.Shapes.Item("group${i}_card")
        $targetDays = $slide.Shapes.Item("group${i}_days")
        $targetName = $slide.Shapes.Item("group${i}_name")
        $existingBg = Get-ShapeIfExists $slide "group${i}_days_bg"

        # Add the missing white background block behind the days label.
        if ($null -eq $existingBg) {
            $existingBg = Copy-RelativeShape $slide $sourceDaysBg $sourceCard $targetCard "group${i}_days_bg"
        }

        # Keep the layer order so the background stays behind the days text.
        $existingBg.ZOrder(1) | Out-Null

        # Make the days text color match the group name color.
        $targetDays.TextFrame.TextRange.Font.Color.RGB = $targetName.TextFrame.TextRange.Font.Color.RGB
    }

    $presentation.Save()
    $presentation.Close()
    $powerPoint.Quit()
    "Done: $OutputPath"
} finally {
    if ($presentation -ne $null) {
        try { $presentation.Close() } catch {}
    }
    if ($powerPoint -ne $null) {
        try { $powerPoint.Quit() } catch {}
    }
}
