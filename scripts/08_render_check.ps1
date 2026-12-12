# Export Word docs to PDF (and report page counts) and PowerPoint slides to PNG, for checking and sending.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$docs = Join-Path $root "docs"
$prev = Join-Path $docs "preview"
New-Item -ItemType Directory -Force $prev | Out-Null

$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0; $w.Options.DoNotPromptForConvert = $true
try {
    Get-ChildItem $docs -Filter *.docx | ForEach-Object {
        $d = $w.Documents.Open($_.FullName, $false, $true, $false, "", "", $true, "", "", 0, 0, $false, $true)
        $pages = $d.ComputeStatistics(2)
        $pdf = Join-Path $docs ($_.BaseName + ".pdf")
        $d.ExportAsFixedFormat($pdf, 17)
        $d.Close($false)
        "{0}: {1} pages" -f $_.Name, $pages
    }
} finally { $w.Quit() }

$p = New-Object -ComObject PowerPoint.Application
try {
    $pres = $p.Presentations.Open((Join-Path $docs "HeatWatch_Summary_Deck.pptx"), $true, $false, $false)
    $i = 1
    foreach ($s in $pres.Slides) { $s.Export((Join-Path $prev "slide$i.png"), "PNG", 1600, 900); $i++ }
    $pres.SaveAs((Join-Path $docs "HeatWatch_Summary_Deck.pdf"), 32)
    $pres.Close()
    "slides exported: $($i-1)"
} finally { $p.Quit() }

