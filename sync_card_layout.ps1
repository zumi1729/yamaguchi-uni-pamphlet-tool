param(
    [string]$InputPath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v2.pptx',
    [string]$OutputPath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up_v3.pptx'
)

$ErrorActionPreference = 'Stop'

function Copy-ShapeLayout($sourceShape, $targetShape, $sourceCard, $targetCard) {
    $dx = $sourceShape.Left - $sourceCard.Left
    $dy = $sourceShape.Top - $sourceCard.Top

    $sourceShape.PickUp()
    $targetShape.Apply()

    $targetShape.Left = $targetCard.Left + $dx
    $targetShape.Top = $targetCard.Top + $dy
    $targetShape.Width = $sourceShape.Width
    $targetShape.Height = $sourceShape.Height

    if ($sourceShape.HasTextFrame -and $targetShape.HasTextFrame) {
        $targetShape.TextFrame.TextRange.Text = $sourceShape.TextFrame.TextRange.Text
    }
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
    $suffixes = @('card', 'header', 'booth_box', 'name', 'days', 'image', 'pr', 'sns_line', 'sns')

    foreach ($i in 2..6) {
        $targetCard = $slide.Shapes.Item("group${i}_card")
        foreach ($suffix in $suffixes) {
            $sourceShape = $slide.Shapes.Item("group1_${suffix}")
            $targetShape = $slide.Shapes.Item("group${i}_${suffix}")
            Copy-ShapeLayout $sourceShape $targetShape $sourceCard $targetCard
        }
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
