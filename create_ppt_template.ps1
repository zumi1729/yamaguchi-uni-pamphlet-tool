param(
    [string]$OutputPath = 'C:\Users\winni\festival-pamphlet-tool\pamphlet_template_a4_portrait_6up.pptx'
)

$ErrorActionPreference = 'Stop'

function Add-TextBox($slide, $name, $left, $top, $width, $height, $text, $fontSize, $bold, $align) {
    $shape = $slide.Shapes.AddTextbox(1, $left, $top, $width, $height)
    $shape.Name = $name
    $shape.TextFrame.TextRange.Text = $text
    $shape.TextFrame.TextRange.Font.Size = $fontSize
    $shape.TextFrame.TextRange.Font.Bold = [int]($bold)
    $shape.TextFrame.TextRange.ParagraphFormat.Alignment = $align
    $shape.TextFrame.WordWrap = -1
    $shape.TextFrame.AutoSize = 0
    return $shape
}

function Add-Card($slide, $index, $left, $top, $width, $height) {
    $borderColor = 0x6D6256
    $labelColor = 0xD7E6F2
    $mutedColor = 0x7A736C
    $headerFill = 0xF1ECE6

    $card = $slide.Shapes.AddShape(1, $left, $top, $width, $height)
    $card.Name = "group${index}_card"
    $card.Fill.ForeColor.RGB = 0xF9F7F4
    $card.Line.ForeColor.RGB = $borderColor
    $card.Line.Weight = 1.25

    $innerLeft = $left + 10
    $innerTop = $top + 10
    $innerWidth = $width - 20
    $headerHeight = 38
    $imageTop = $innerTop + 46
    $imageHeight = 108
    $prTop = $imageTop + $imageHeight + 8
    $prHeight = 48
    $snsTop = $top + $height - 24

    $header = $slide.Shapes.AddShape(1, $innerLeft, $innerTop, $innerWidth, $headerHeight)
    $header.Name = "group${index}_header"
    $header.Fill.ForeColor.RGB = $headerFill
    $header.Line.ForeColor.RGB = $borderColor
    $header.Line.Weight = 0.75

    $booth = $slide.Shapes.AddShape(1, ($innerLeft + 6), ($innerTop + 7), 40, 24)
    $booth.Name = "group${index}_booth_box"
    $booth.Fill.ForeColor.RGB = $labelColor
    $booth.Line.ForeColor.RGB = $borderColor
    $booth.Line.Weight = 0.75
    $booth.TextFrame.TextRange.Text = '0'
    $booth.TextFrame.TextRange.Font.Size = 14
    $booth.TextFrame.TextRange.Font.Bold = -1
    $booth.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    $booth.TextFrame.VerticalAnchor = 3

    $null = Add-TextBox $slide "group${index}_name" ($innerLeft + 54) ($innerTop + 4) ($innerWidth - 60) 18 'Group Name' 14 $true 1
    $days = Add-TextBox $slide "group${index}_days" ($innerLeft + 54) ($innerTop + 20) ($innerWidth - 60) 14 'Days' 9 $false 1
    $days.TextFrame.TextRange.Font.Color.RGB = $mutedColor

    $image = $slide.Shapes.AddShape(1, $innerLeft, $imageTop, $innerWidth, $imageHeight)
    $image.Name = "group${index}_image"
    $image.Fill.ForeColor.RGB = 0xEEE8E1
    $image.Line.ForeColor.RGB = $mutedColor
    $image.Line.DashStyle = 4
    $image.TextFrame.TextRange.Text = 'IMAGE'
    $image.TextFrame.TextRange.Font.Size = 11
    $image.TextFrame.TextRange.Font.Bold = -1
    $image.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    $image.TextFrame.VerticalAnchor = 3

    $null = Add-TextBox $slide "group${index}_pr" $innerLeft $prTop $innerWidth $prHeight 'PR Text' 10 $false 1

    $snsLine = $slide.Shapes.AddLine($innerLeft, ($snsTop - 4), ($left + $width - 10), ($snsTop - 4))
    $snsLine.Name = "group${index}_sns_line"
    $snsLine.Line.ForeColor.RGB = 0xD8D1C8
    $snsLine.Line.Weight = 0.75

    $sns = Add-TextBox $slide "group${index}_sns" $innerLeft $snsTop $innerWidth 14 '' 8 $false 1
    $sns.TextFrame.TextRange.Font.Color.RGB = $mutedColor
}

$powerPoint = $null
$presentation = $null

try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1

    $presentation = $powerPoint.Presentations.Add()

    # A4 portrait in points.
    $presentation.PageSetup.SlideWidth = 595.3
    $presentation.PageSetup.SlideHeight = 841.9

    $slide = $presentation.Slides.Add(1, 12)
    $slide.FollowMasterBackground = 0
    $slide.Background.Fill.ForeColor.RGB = 0xFCFBF8

    $title = Add-TextBox $slide 'page_title' 28 16 420 24 'Pamphlet Template' 18 $true 1
    $title.TextFrame.TextRange.Font.Color.RGB = 0x4A443F

    $subtitle = Add-TextBox $slide 'page_subtitle' 28 40 420 14 'A4 portrait / 6 groups per page / image on right' 9 $false 1
    $subtitle.TextFrame.TextRange.Font.Color.RGB = 0x7A736C

    $marginLeft = 28
    $marginTop = 64
    $gapX = 16
    $gapY = 14
    $cardWidth = 261
    $cardHeight = 236

    for ($i = 0; $i -lt 6; $i++) {
        $col = $i % 2
        $row = [math]::Floor($i / 2)
        $left = $marginLeft + (($cardWidth + $gapX) * $col)
        $top = $marginTop + (($cardHeight + $gapY) * $row)
        Add-Card $slide ($i + 1) $left $top $cardWidth $cardHeight
    }

    $footer = Add-TextBox $slide 'page_footer' 28 820 520 10 'Placeholder names are set for automation: group1_name ... group6_image' 8 $false 1
    $footer.TextFrame.TextRange.Font.Color.RGB = 0x8B857F

    $presentation.SaveAs($OutputPath)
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
