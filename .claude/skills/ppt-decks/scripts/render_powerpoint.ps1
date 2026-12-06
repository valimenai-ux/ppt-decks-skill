param(
    [Parameter(Mandatory=$true)][string]$InputPptx,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [int]$Dpi = 144
)
$ErrorActionPreference = 'Stop'
$sourcePath = (Resolve-Path -LiteralPath $InputPptx).Path
if ([IO.Path]::GetExtension($sourcePath).ToLowerInvariant() -ne '.pptx') {
    throw 'Only .pptx files are accepted.'
}
if ($Dpi -lt 72 -or $Dpi -gt 300) { throw 'Dpi must be between 72 and 300.' }
[IO.Directory]::CreateDirectory($OutputDirectory) | Out-Null
$targetPath = (Resolve-Path -LiteralPath $OutputDirectory).Path
$pptApplication = $null
$deck = $null
$initialCount = -1
$originalSecurity = $null
$measurements = [Collections.Generic.List[object]]::new()
try {
    $pptApplication = New-Object -ComObject PowerPoint.Application
    $initialCount = $pptApplication.Presentations.Count
    $originalSecurity = $pptApplication.AutomationSecurity
    $pptApplication.AutomationSecurity = 3
    # ReadOnly=true, Untitled=false, WithWindow=false. Never save the source.
    $deck = $pptApplication.Presentations.Open($sourcePath, -1, 0, 0)
    $pixelWidth = [int][Math]::Round($deck.PageSetup.SlideWidth / 72 * $Dpi)
    $pixelHeight = [int][Math]::Round($deck.PageSetup.SlideHeight / 72 * $Dpi)
    foreach ($slide in $deck.Slides) {
        $pngPath = Join-Path $targetPath ('slide-{0:D3}.png' -f $slide.SlideIndex)
        $slide.Export($pngPath, 'PNG', $pixelWidth, $pixelHeight)
        foreach ($shape in $slide.Shapes) {
            if ($shape.HasTextFrame -and $shape.TextFrame2.HasText) {
                $frame = $shape.TextFrame2
                $measurements.Add(@{
                    slide = $slide.SlideIndex; name = $shape.Name
                    text_height = $frame.TextRange.BoundHeight
                    text_width = $frame.TextRange.BoundWidth
                    available_height = $shape.Height - $frame.MarginTop - $frame.MarginBottom
                    available_width = $shape.Width - $frame.MarginLeft - $frame.MarginRight
                })
            }
        }
    }
    $result = @{ slide_count = $deck.Slides.Count; text_bounds = @($measurements.ToArray()) }
    $result | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $targetPath 'powerpoint-metrics.json') -Encoding UTF8
}
finally {
    if ($null -ne $deck) {
        $deck.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($deck)
    }
    if ($null -ne $pptApplication) {
        if ($null -ne $originalSecurity) { $pptApplication.AutomationSecurity = $originalSecurity }
        # Leave any pre-existing PowerPoint session and its presentations alone.
        if ($initialCount -eq 0 -and $pptApplication.Presentations.Count -eq 0) { $pptApplication.Quit() }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pptApplication)
    }
}
