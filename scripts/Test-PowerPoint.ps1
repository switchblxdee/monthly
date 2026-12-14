# Run locally on Windows with desktop Microsoft PowerPoint installed.
# No network requests, no source modification, no macro execution.
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$Presentation,
    [string]$OutputDirectory,
    [ValidateRange(0,10)][double]$TolerancePoints = 1.5,
    [switch]$SkipRoundTrip
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
if ($env:OS -ne 'Windows_NT') { throw 'This verifier requires Windows and desktop Microsoft PowerPoint.' }
$source = (Resolve-Path -LiteralPath $Presentation).Path
if ([IO.Path]::GetExtension($source) -ne '.pptx') { throw 'Use an ordinary .pptx file, not a macro-enabled presentation.' }
if (-not $OutputDirectory) {
    $OutputDirectory = Join-Path (Split-Path $source) ('PowerPoint-check-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [Guid]::NewGuid().ToString('N').Substring(0,8))
}
if (Test-Path -LiteralPath $OutputDirectory) { throw 'OutputDirectory must be a new directory so existing results cannot be overwritten.' }
$out = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$copy = Join-Path $out 'input-copy.pptx'
Copy-Item -LiteralPath $source -Destination $copy
$issues = New-Object 'System.Collections.Generic.List[object]'
$blocks = New-Object 'System.Collections.Generic.List[object]'
$fonts = New-Object 'System.Collections.Generic.HashSet[string]'
$report = [ordered]@{
    format_version=2; verified=$false; native_application='Microsoft PowerPoint for Windows'
    source_sha256=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant()
    started_utc=[DateTime]::UtcNow.ToString('o'); os=[Environment]::OSVersion.VersionString
    powerpoint_version=$null; slide_count=0; checked_text_blocks=0; issues=$issues
    automatic_repair_detection='Not guaranteed by COM; confirm no recovery dialog during opening.'
    font_substitution_detection='Font.Name reports the requested family per text frame; a mixed name is recorded explicitly. This is not proof of the face used for every glyph. Review exported images/PDF.'
    visual_review_required=$true; roundtrip_checked=$false; fatal_error=$null
    roundtrip_font_embedding='PowerPoint default; verifier does not force font embedding.'
}

function Inspect-Shape($shape, [int]$slideNumber, [string]$path, [string]$pass) {
    if ([int]$shape.Type -eq 6) { # msoGroup
        for ($g=1; $g -le $shape.GroupItems.Count; $g++) { Inspect-Shape $shape.GroupItems.Item($g) $slideNumber "$path/$g" $pass }
        return
    }
    if ($shape.HasTable -eq -1) {
        for ($row=1; $row -le $shape.Table.Rows.Count; $row++) {
            for ($col=1; $col -le $shape.Table.Columns.Count; $col++) {
                try { $cell = $shape.Table.Cell($row,$col).Shape; Inspect-Text $cell $slideNumber "$path/cell-$row-$col" $pass }
                catch { $issues.Add(@{pass=$pass;slide=$slideNumber;block="$path/cell-$row-$col";code='cell_not_checked';error=$_.Exception.Message}) }
            }
        }
        return
    }
    Inspect-Text $shape $slideNumber $path $pass
}

function Inspect-Text($shape, [int]$slideNumber, [string]$path, [string]$pass) {
    if ($shape.HasTextFrame -ne -1) { return }
    $frame=$shape.TextFrame2
    if ($frame.HasText -ne -1) { return }
    $range=$frame.TextRange
    if (-not ([string]$range.Text).Trim()) { return }
    $rotation=[double]$shape.Rotation
    if ([math]::Abs($rotation % 360) -gt 0.1 -or [int]$frame.Orientation -ne 1) {
        $issues.Add(@{pass=$pass;slide=$slideNumber;block=$path;code='rotated_text_requires_review'})
        return
    }
    $availableWidth=[double]$shape.Width-[double]$frame.MarginLeft-[double]$frame.MarginRight
    $availableHeight=[double]$shape.Height-[double]$frame.MarginTop-[double]$frame.MarginBottom
    $boundWidth=[double]$range.BoundWidth; $boundHeight=[double]$range.BoundHeight
    $frameLeft=[double]$shape.Left+[double]$frame.MarginLeft
    $frameTop=[double]$shape.Top+[double]$frame.MarginTop
    $textLeft=[double]$range.BoundLeft; $textTop=[double]$range.BoundTop
    $record=@{pass=$pass;slide=$slideNumber;block=$path;available_width_pt=$availableWidth;available_height_pt=$availableHeight;text_width_pt=$boundWidth;text_height_pt=$boundHeight;frame_left_pt=$frameLeft;frame_top_pt=$frameTop;text_left_pt=$textLeft;text_top_pt=$textTop;auto_size=[int]$frame.AutoSize}
    $blocks.Add($record)
    if ($boundWidth -gt $availableWidth+$TolerancePoints -or $boundHeight -gt $availableHeight+$TolerancePoints) {
        $issues.Add($record + @{code='text_overflow'})
    }
    # Width and height can fit while an incorrect anchor/baseline puts the text
    # outside the frame. Compare all four edges in PowerPoint slide coordinates.
    if ($textLeft -lt $frameLeft-$TolerancePoints -or $textTop -lt $frameTop-$TolerancePoints -or
        $textLeft+$boundWidth -gt $frameLeft+$availableWidth+$TolerancePoints -or
        $textTop+$boundHeight -gt $frameTop+$availableHeight+$TolerancePoints) {
        $issues.Add($record + @{code='text_outside_frame'})
    }
    if ([int]$frame.AutoSize -ne 0) { $issues.Add(@{pass=$pass;slide=$slideNumber;block=$path;code='application_auto_fit_enabled';auto_size=[int]$frame.AutoSize}) }
    $fontName=[string]$range.Font.Name
    if (-not $fontName) { $fontName='[mixed requested fonts]' }
    [void]$fonts.Add($fontName)
}

function Inspect-Presentation($deck, [string]$pass) {
    for ($s=1; $s -le $deck.Slides.Count; $s++) {
        $slide=$deck.Slides.Item($s)
        for ($i=1; $i -le $slide.Shapes.Count; $i++) {
            try { Inspect-Shape $slide.Shapes.Item($i) $s "shape-$i" $pass }
            catch { $issues.Add(@{pass=$pass;slide=$s;block="shape-$i";code='shape_not_checked';error=$_.Exception.Message}) }
        }
    }
}

$app=$null; $deck=$null; $ownApp=$false; $security=$null
try {
    try { $app=[Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
    catch { $app=New-Object -ComObject PowerPoint.Application; $ownApp=$true }
    $security=$app.AutomationSecurity
    $app.AutomationSecurity=3 # msoAutomationSecurityForceDisable
    $report.powerpoint_version=[string]$app.Version
    $deck=$app.Presentations.Open($copy,-1,0,0) # ReadOnly; not Untitled; no document window
    $report.slide_count=[int]$deck.Slides.Count
    if ($report.slide_count -eq 0) { $issues.Add(@{code='empty_presentation'}) }
    Inspect-Presentation $deck 'opened'
    if ($blocks.Count -eq 0) { $issues.Add(@{code='no_text_measured'}) }
    $deck.ExportAsFixedFormat((Join-Path $out 'powerpoint.pdf'),2)
    $images=New-Item -ItemType Directory -Path (Join-Path $out 'slides')
    $imageHeight=[int][math]::Round(1920*$deck.PageSetup.SlideHeight/$deck.PageSetup.SlideWidth)
    for ($s=1; $s -le $deck.Slides.Count; $s++) { $deck.Slides.Item($s).Export((Join-Path $images.FullName ('slide-{0:D3}.png' -f $s)),'PNG',1920,$imageHeight) }
    if (-not $SkipRoundTrip) {
        $saved=Join-Path $out 'powerpoint-roundtrip.pptx'
        $deck.SaveCopyAs($saved,24) # ppSaveAsOpenXMLPresentation; leave font embedding at its default
        $deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck);$deck=$null
        $deck=$app.Presentations.Open($saved,-1,0,0)
        if ($deck.Slides.Count -ne $report.slide_count) { $issues.Add(@{code='roundtrip_slide_count_changed'}) }
        Inspect-Presentation $deck 'roundtrip'
        $report.roundtrip_checked=$true
    }
    $report.verified=($issues.Count -eq 0)
} catch { $report.fatal_error=$_.Exception.Message }
finally {
    if ($null -ne $deck) { try { $deck.Close() } catch {};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
    if ($null -ne $app) {
        if ($null -ne $security) { try { $app.AutomationSecurity=$security } catch {} }
        # Never quit an existing user session or close their other presentations.
        if ($ownApp) { try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {} }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    $report.checked_text_blocks=$blocks.Count
    $report.fonts_requested=@($fonts | Sort-Object)
    $report.text_bounds=$blocks
    $report.finished_utc=[DateTime]::UtcNow.ToString('o')
    $report.source_unchanged=((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant() -eq $report.source_sha256)
    if (-not $report.source_unchanged) { $report.verified=$false }
    $report | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $out 'report.json') -Encoding UTF8
}
Write-Output "PowerPoint check: $out"
Write-Output "Slides: $($report.slide_count); issues: $($issues.Count); native bounds passed: $($report.verified)"
Write-Output 'Review the exported PNG/PDF and confirm no font substitution or file recovery dialog.'
if (-not $report.verified) { exit 1 }
