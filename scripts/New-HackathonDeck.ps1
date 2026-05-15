[CmdletBinding()]
param(
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($scriptRoot)) {
    $scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}
if ([string]::IsNullOrWhiteSpace($scriptRoot)) {
    $scriptRoot = Join-Path (Get-Location).Path 'scripts'
}

$submissionRoot = Resolve-Path (Join-Path $scriptRoot '..\Hackathon Submission')
$pdfPath = Join-Path $submissionRoot.Path 'Hackathon 2026 PCI Dashboard Submission Board.pdf'
$templatePageDirectory = Join-Path $submissionRoot.Path 'template-pages'

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $submissionRoot.Path 'PCI Dashboard Hackathon Submission Deck.pptx'
}

$outputDirectory = Split-Path -Parent $OutputPath
if ([string]::IsNullOrWhiteSpace($outputDirectory)) {
    $outputDirectory = (Get-Location).Path
}
elseif (-not (Test-Path $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}
$outputFullPath = Join-Path (Resolve-Path $outputDirectory).Path (Split-Path -Leaf $OutputPath)

function Extract-TemplateImages {
    param(
        [string]$PdfPath,
        [string]$OutputDirectory
    )

    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    $bytes = [IO.File]::ReadAllBytes((Resolve-Path $PdfPath).Path)
    $text = [Text.Encoding]::ASCII.GetString($bytes)
    $matches = [regex]::Matches($text, '(?s)<</Type /XObject\s*/Subtype /Image.*?/Filter /DCTDecode\s*/Length (\d+)>>\s*stream\r?\n')

    if ($matches.Count -lt 10) {
        throw "Expected at least 10 embedded template images in $PdfPath, found $($matches.Count)."
    }

    for ($i = 0; $i -lt 10; $i += 1) {
        $match = $matches[$i]
        $length = [int]$match.Groups[1].Value
        $start = $match.Index + $match.Length
        $imageBytes = New-Object byte[] $length
        [Array]::Copy($bytes, $start, $imageBytes, 0, $length)
        [IO.File]::WriteAllBytes((Join-Path $OutputDirectory ('template-page-{0:D2}.jpg' -f ($i + 1))), $imageBytes)
    }
}

function Add-Background {
    param($Slide, [string]$ImagePath)

    $picture = $Slide.Shapes.AddPicture($ImagePath, $false, $true, 0, 0, 960, 540)
    $picture.ZOrder(1)
}

function Add-Patch {
    param(
        $Slide,
        [float]$Left,
        [float]$Top,
        [float]$Width,
        [float]$Height,
        [int]$Color = 0xFFFFFF
    )

    $shape = $Slide.Shapes.AddShape(1, $Left, $Top, $Width, $Height)
    $shape.Fill.ForeColor.RGB = $Color
    $shape.Line.Visible = 0
    return $shape
}

function Add-TextBox {
    param(
        $Slide,
        [float]$Left,
        [float]$Top,
        [float]$Width,
        [float]$Height,
        [string]$Text,
        [float]$FontSize,
        [int]$Color = 0x1A2B4A,
        [bool]$Bold = $false,
        [string]$FontName = 'Aptos',
        [int]$Alignment = 1
    )

    $shape = $Slide.Shapes.AddTextbox(1, $Left, $Top, $Width, $Height)
    $shape.TextFrame.MarginLeft = 0
    $shape.TextFrame.MarginRight = 0
    $shape.TextFrame.MarginTop = 0
    $shape.TextFrame.MarginBottom = 0
    $shape.TextFrame.WordWrap = -1
    $shape.TextFrame.AutoSize = 0
    $shape.TextFrame.TextRange.Text = $Text
    $shape.TextFrame.TextRange.Font.Name = $FontName
    $shape.TextFrame.TextRange.Font.Size = $FontSize
    $shape.TextFrame.TextRange.Font.Color.RGB = $Color
    $shape.TextFrame.TextRange.ParagraphFormat.Alignment = $Alignment
    if ($Bold) {
        $shape.TextFrame.TextRange.Font.Bold = -1
    }
    return $shape
}

function Add-Item {
    param(
        $Slide,
        [float]$Left,
        [float]$Top,
        [float]$Width,
        [string]$Heading,
        [string]$Body,
        [float]$HeadingSize = 14,
        [float]$BodySize = 11
    )

    Add-TextBox -Slide $Slide -Left $Left -Top $Top -Width $Width -Height 22 -Text $Heading -FontSize $HeadingSize -Color 0x1A2B4A -Bold $true | Out-Null
    if (-not [string]::IsNullOrWhiteSpace($Body)) {
        Add-TextBox -Slide $Slide -Left $Left -Top ($Top + 22) -Width $Width -Height 42 -Text $Body -FontSize $BodySize -Color 0x687482 | Out-Null
    }
}

function Add-Bullets {
    param(
        $Slide,
        [string[]]$Items,
        [float]$Left,
        [float]$Top,
        [float]$Width,
        [float]$Height,
        [float]$FontSize = 13
    )

    $text = ($Items | ForEach-Object { "• $_" }) -join "`r"
    $shape = Add-TextBox -Slide $Slide -Left $Left -Top $Top -Width $Width -Height $Height -Text $text -FontSize $FontSize -Color 0x687482
    $shape.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 8
    return $shape
}

if (-not (Test-Path (Join-Path $templatePageDirectory 'template-page-10.jpg'))) {
    Extract-TemplateImages -PdfPath $pdfPath -OutputDirectory $templatePageDirectory
}

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$presentation = $null

try {
    $presentation = $ppt.Presentations.Add()
    $presentation.PageSetup.SlideWidth = 960
    $presentation.PageSetup.SlideHeight = 540

    for ($i = 1; $i -le 10; $i += 1) {
        $slide = $presentation.Slides.Add($i, 12)
        Add-Background -Slide $slide -ImagePath (Join-Path $templatePageDirectory ('template-page-{0:D2}.jpg' -f $i))
    }

    # Slide 1: title
    $slide = $presentation.Slides.Item(1)
    Add-Patch -Slide $slide -Left 76 -Top 278 -Width 550 -Height 96 | Out-Null
    Add-TextBox -Slide $slide -Left 86 -Top 292 -Width 500 -Height 34 -Text 'PCI Dashboard Assistant' -FontSize 25 -Color 0x687482 | Out-Null
    Add-TextBox -Slide $slide -Left 86 -Top 338 -Width 430 -Height 26 -Text "Team #67 - PCI D'Resistance" -FontSize 15 -Color 0x1A2B4A -Bold $true | Out-Null

    # Slide 2: team + challenge
    $slide = $presentation.Slides.Item(2)
    Add-Patch -Slide $slide -Left 78 -Top 148 -Width 380 -Height 230 | Out-Null
    Add-Patch -Slide $slide -Left 500 -Top 160 -Width 390 -Height 170 | Out-Null
    $teamLines = @(
        'Donald Kubasak - Team Lead, InfoSec',
        'Andrew Kerr - InfoSec',
        'Denise Allen-Duff - InfoSec',
        'Ifeoma Onwe - InfoSec',
        'Tushar Borchate - Insights Engineering',
        'Varunteja Reddy - Insights Engineering',
        'Akriti Dubey - Insights Engineering'
    )
    Add-Bullets -Slide $slide -Items $teamLines -Left 86 -Top 152 -Width 360 -Height 220 -FontSize 10.5 | Out-Null
    Add-TextBox -Slide $slide -Left 500 -Top 170 -Width 390 -Height 50 -Text 'How might we make club compliance information directly available to account managers?' -FontSize 18 -Color 0x1A2B4A -Bold $true -FontName 'Georgia' | Out-Null
    Add-TextBox -Slide $slide -Left 500 -Top 235 -Width 380 -Height 88 -Text 'Compliance status and fee questions currently require manual Viking Cloud lookups by a limited set of users. Self-service access improves customer response time and reduces operational burden.' -FontSize 12 -Color 0x687482 | Out-Null

    # Slide 3: big idea
    $slide = $presentation.Slides.Item(3)
    Add-Patch -Slide $slide -Left 82 -Top 272 -Width 800 -Height 86 | Out-Null
    Add-Patch -Slide $slide -Left 76 -Top 356 -Width 700 -Height 42 | Out-Null
    Add-TextBox -Slide $slide -Left 90 -Top 276 -Width 800 -Height 58 -Text 'A compliance-over-time dashboard enables fast, confident lookup of current status, historic evidence, and the reasons a club is not compliant.' -FontSize 19 -Color 0x1A2B4A | Out-Null
    Add-TextBox -Slide $slide -Left 76 -Top 368 -Width 210 -Height 24 -Text 'Prompt answers' -FontSize 13 -Color 0x1A2B4A -Bold $true | Out-Null
    Add-TextBox -Slide $slide -Left 278 -Top 368 -Width 250 -Height 24 -Text 'No manual portal lookup' -FontSize 13 -Color 0x1A2B4A -Bold $true | Out-Null
    Add-TextBox -Slide $slide -Left 526 -Top 368 -Width 270 -Height 24 -Text 'Deterministic evidence' -FontSize 13 -Color 0x1A2B4A -Bold $true | Out-Null

    # Slide 4: current workflow + pain points
    $slide = $presentation.Slides.Item(4)
    Add-Patch -Slide $slide -Left 104 -Top 238 -Width 380 -Height 214 | Out-Null
    Add-Patch -Slide $slide -Left 510 -Top 254 -Width 360 -Height 178 | Out-Null
    Add-Item -Slide $slide -Left 106 -Top 246 -Width 340 -Heading 'Customer asks about fee or status' -Body 'Question starts with CSR or account manager.' -HeadingSize 13 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 106 -Top 290 -Width 340 -Heading 'Request is forwarded' -Body 'CSR routes to InfoSec or Merchant Services.' -HeadingSize 13 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 106 -Top 334 -Width 340 -Heading 'Portal research is required' -Body 'A Viking Cloud user checks status, SAQ, scan, and history.' -HeadingSize 13 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 106 -Top 378 -Width 340 -Heading 'Answer is routed back' -Body 'Customer waits while evidence is gathered.' -HeadingSize 13 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 514 -Top 260 -Width 330 -Heading 'Unclear escalation' -Body 'CSR may not know who can research the answer.' -HeadingSize 12.5 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 514 -Top 318 -Width 330 -Heading 'Limited access and expertise' -Body 'Only a small group can interpret the portal data.' -HeadingSize 12.5 -BodySize 10 | Out-Null
    Add-Item -Slide $slide -Left 514 -Top 376 -Width 330 -Heading 'Scattered information' -Body 'Status, SAQ, scan, and history take time to connect.' -HeadingSize 12.5 -BodySize 10 | Out-Null

    # Slide 5: future-state workflow
    $slide = $presentation.Slides.Item(5)
    Add-Patch -Slide $slide -Left 118 -Top 300 -Width 116 -Height 46 -Color 0xF7F9FC | Out-Null
    Add-Patch -Slide $slide -Left 344 -Top 300 -Width 142 -Height 46 -Color 0xF7F9FC | Out-Null
    Add-Patch -Slide $slide -Left 568 -Top 300 -Width 142 -Height 46 -Color 0xF7F9FC | Out-Null
    Add-Patch -Slide $slide -Left 790 -Top 300 -Width 120 -Height 46 -Color 0xF7F9FC | Out-Null
    Add-Item -Slide $slide -Left 116 -Top 298 -Width 120 -Heading 'Question' -Body 'User searches by MID or delegate.' -HeadingSize 12 -BodySize 9 | Out-Null
    Add-Item -Slide $slide -Left 342 -Top 298 -Width 146 -Heading 'Dashboard' -Body 'Status, history, and blockers are visible.' -HeadingSize 12 -BodySize 9 | Out-Null
    Add-Item -Slide $slide -Left 566 -Top 298 -Width 150 -Heading 'GPT Assist' -Body 'Reference data supports related questions.' -HeadingSize 12 -BodySize 9 | Out-Null
    Add-Item -Slide $slide -Left 788 -Top 298 -Width 130 -Heading 'Response' -Body 'Clear answer with evidence.' -HeadingSize 12 -BodySize 9 | Out-Null
    Add-Patch -Slide $slide -Left 260 -Top 385 -Width 500 -Height 26 | Out-Null
    Add-TextBox -Slide $slide -Left 260 -Top 386 -Width 500 -Height 24 -Text 'Faster response time     Fewer manual escalations     Clearer customer communication' -FontSize 12 -Color 0x1A2B4A -Bold $true -Alignment 2 | Out-Null

    # Slide 6: working MVP demo
    $slide = $presentation.Slides.Item(6)
    Add-Patch -Slide $slide -Left 252 -Top 250 -Width 150 -Height 124 -Color 0xFFE978 | Out-Null
    Add-TextBox -Slide $slide -Left 258 -Top 274 -Width 138 -Height 70 -Text "Dashboard`rDemo" -FontSize 22 -Color 0x172026 -Alignment 2 | Out-Null
    Add-Patch -Slide $slide -Left 640 -Top 216 -Width 285 -Height 230 | Out-Null
    Add-Item -Slide $slide -Left 650 -Top 220 -Width 260 -Heading 'Grouped AOC delegate view' -Body 'Clubs that share compliance status are shown together.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 650 -Top 292 -Width 260 -Heading 'Visible non-compliance reasons' -Body 'SAQ, scan, expired validation, and never validated blockers are called out.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 650 -Top 374 -Width 260 -Heading '90-day history + GPT workflow' -Body 'Compliance trends support fee questions and a custom GPT reference set.' -HeadingSize 13 -BodySize 10.5 | Out-Null

    # Slide 7: AI use product + build
    $slide = $presentation.Slides.Item(7)
    Add-Patch -Slide $slide -Left 74 -Top 154 -Width 370 -Height 190 | Out-Null
    Add-Patch -Slide $slide -Left 542 -Top 154 -Width 360 -Height 190 | Out-Null
    Add-Item -Slide $slide -Left 78 -Top 160 -Width 340 -Heading 'Extract key data elements' -Body 'AI helped identify the fields needed for a visual compliance dashboard.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 78 -Top 224 -Width 340 -Heading 'Aggregate daily reports' -Body 'Historical snapshots became a rolling compliance-over-time view.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 78 -Top 288 -Width 340 -Heading 'Answer compliance questions' -Body 'A custom GPT can reason over dashboard reference data.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 548 -Top 160 -Width 320 -Heading 'Codex built the dashboard' -Body 'Iterated visual design, grouping logic, and compliance rules.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 548 -Top 238 -Width 320 -Heading 'Codex generated history matrices' -Body 'Created 5-day and 90-day status workbooks for GPT ingestion.' -HeadingSize 13 -BodySize 10.5 | Out-Null
    Add-Item -Slide $slide -Left 548 -Top 316 -Width 320 -Heading 'ChatGPT created the assistant' -Body 'The custom GPT supports simple dashboard questions.' -HeadingSize 13 -BodySize 10.5 | Out-Null

    # Slide 8: impact + value
    $slide = $presentation.Slides.Item(8)
    Add-Patch -Slide $slide -Left 142 -Top 226 -Width 470 -Height 226 -Color 0xF7F9FC | Out-Null
    Add-Patch -Slide $slide -Left 640 -Top 274 -Width 260 -Height 150 | Out-Null
    Add-TextBox -Slide $slide -Left 146 -Top 226 -Width 210 -Height 60 -Text '100%' -FontSize 32 -Color 0x0B8FE8 -Bold $true -FontName 'Georgia' -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 146 -Top 286 -Width 210 -Height 24 -Text 'Back-end research time saved' -FontSize 11 -Color 0x687482 -Bold $true -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 385 -Top 226 -Width 210 -Height 60 -Text '3-5/mo' -FontSize 32 -Color 0x0B8FE8 -Bold $true -FontName 'Georgia' -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 385 -Top 286 -Width 210 -Height 24 -Text 'Current estimated request volume' -FontSize 11 -Color 0x687482 -Bold $true -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 146 -Top 338 -Width 210 -Height 60 -Text '10-30m' -FontSize 32 -Color 0x0B8FE8 -Bold $true -FontName 'Georgia' -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 146 -Top 398 -Width 210 -Height 24 -Text 'Current time per task' -FontSize 11 -Color 0x687482 -Bold $true -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 385 -Top 338 -Width 210 -Height 60 -Text '100%' -FontSize 32 -Color 0x0B8FE8 -Bold $true -FontName 'Georgia' -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 385 -Top 398 -Width 210 -Height 24 -Text 'Error reduction target' -FontSize 11 -Color 0x687482 -Bold $true -Alignment 2 | Out-Null
    Add-Bullets -Slide $slide -Items @('Faster customer responses', 'Clearer evidence for PCI questions', 'Less dependency on limited portal access', 'Dollar savings modest; experience improvement meaningful') -Left 640 -Top 278 -Width 260 -Height 142 -FontSize 11.5 | Out-Null

    # Slide 9: next steps
    $slide = $presentation.Slides.Item(9)
    Add-Patch -Slide $slide -Left 82 -Top 288 -Width 230 -Height 142 | Out-Null
    Add-Patch -Slide $slide -Left 374 -Top 288 -Width 245 -Height 142 | Out-Null
    Add-Patch -Slide $slide -Left 668 -Top 288 -Width 230 -Height 142 | Out-Null
    Add-Bullets -Slide $slide -Items @('Deploy dashboard internally', 'Request GPT API access', 'Gain Viking Cloud API access') -Left 82 -Top 298 -Width 230 -Height 130 -FontSize 12 | Out-Null
    Add-Bullets -Slide $slide -Items @('Automate daily merchant reports', 'Build rolling 90-day matrices', 'Collect GPT response feedback') -Left 374 -Top 298 -Width 245 -Height 130 -FontSize 12 | Out-Null
    Add-Bullets -Slide $slide -Items @('Refine GPT knowledge base', 'Improve dashboard UX', 'Expand supported questions') -Left 668 -Top 298 -Width 230 -Height 130 -FontSize 12 | Out-Null

    # Slide 10: close
    $slide = $presentation.Slides.Item(10)
    Add-Patch -Slide $slide -Left 72 -Top 232 -Width 820 -Height 128 | Out-Null
    Add-TextBox -Slide $slide -Left 84 -Top 238 -Width 790 -Height 48 -Text 'PCI answers, without the manual lookup loop.' -FontSize 26 -Color 0x1A2B4A -Bold $true -FontName 'Georgia' -Alignment 2 | Out-Null
    Add-TextBox -Slide $slide -Left 120 -Top 302 -Width 720 -Height 48 -Text 'One dashboard for current state, historical evidence, grouped clubs, and compliance blockers. One reference dataset for GPT-assisted answers.' -FontSize 16 -Color 0x687482 -Alignment 2 | Out-Null

    if (Test-Path $outputFullPath) {
        Remove-Item -LiteralPath $outputFullPath -Force
    }
    $presentation.SaveAs($outputFullPath)
}
finally {
    if ($null -ne $presentation) {
        $presentation.Close()
    }
    $ppt.Quit()
}

Write-Host "Generated $outputFullPath"
Write-Host 'Slides: 10'
