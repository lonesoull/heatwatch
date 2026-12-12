# Export printable workbook sheets (SoE, UC, contracts, challenge) to PDF for the repository.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root "docs\exports"
New-Item -ItemType Directory -Force $out | Out-Null
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open((Join-Path $root "excel\HeatWatch_Workbook.xlsx"), 0, $true)
    foreach ($name in @("SoE", "UC", "Contracts_Vendors", "Cooling_Challenge")) {
        $ws = $wb.Worksheets.Item($name)
        $ws.PageSetup.Orientation = 2          # landscape
        $ws.PageSetup.Zoom = $false
        $ws.PageSetup.FitToPagesWide = 1
        $ws.PageSetup.FitToPagesTall = 1
        $ws.ExportAsFixedFormat(0, (Join-Path $out "$name.pdf"))
        "exported $name"
    }
    $wb.Close($false)
} finally { $xl.Quit() }
