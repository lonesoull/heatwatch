# Open the base workbook in Excel, add real PivotTables, recalculate, save the final file.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$src = Join-Path $root "excel\HeatWatch_Workbook_base.xlsx"
$dst = Join-Path $root "excel\HeatWatch_Workbook.xlsx"
if (Test-Path $dst) { Remove-Item $dst -Confirm:$false }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($src)
    $xl.CalculateFull()

    $xlDatabase = 1; $xlRow = 1; $xlColumn = 2; $xlAverage = -4106; $xlMax = -4136; $xlSum = -4157

    function Add-Pivot($name, $title, $note, $rowField, $colField, $values) {
        $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
        $ws.Name = $name
        $ws.Range("A1").Value2 = $title
        $ws.Range("A1").Font.Bold = $true
        $ws.Range("A1").Font.Size = 16
        $ws.Range("A2").Value2 = $note
        $ws.Range("A2").Font.Italic = $true
        $pc = $wb.PivotCaches().Create($xlDatabase, "tblDaily")
        $pt = $pc.CreatePivotTable($ws.Range("A4"), $name)
        $pt.PivotFields($rowField).Orientation = $xlRow
        $pt.PivotFields($colField).Orientation = $xlColumn
        foreach ($v in $values) {
            $df = $pt.AddDataField($pt.PivotFields($v[0]), $v[1], $v[2])
            $df.NumberFormat = $v[3]
        }
        $pt.RowAxisLayout(1)  # tabular
        $ws.Tab.Color = 0x0F66C2
        return $ws
    }

    $null = Add-Pivot "Pivot_Monthly" "Monthly climate, 1991-2026 (PivotTable)" "Average of daily values by month. Refresh: Data > Refresh All." "Month" "Site" @(
        @("Tmax_C", "Avg Tmax (C) ", $xlAverage, "0.0"),
        @("Tw_max_C", "Avg daily max wet-bulb (C) ", $xlAverage, "0.0"),
        @("HI_max_C", "Avg daily max heat index (C) ", $xlAverage, "0.0")
    )
    $null = Add-Pivot "Pivot_Decade" "Change by decade (PivotTable)" "Total days per decade. 2020s covers 2020-Nov 2026 (7 years)." "Decade" "Site" @(
        @("IMD_heatwave_day", "IMD heatwave days ", $xlSum, "0"),
        @("Hot_day_TX90", "Hot days >90th pct ", $xlSum, "0"),
        @("Tw_caution", "Wet-bulb >=28C days ", $xlSum, "0"),
        @("Warm_night_TN90", "Warm nights >90th pct ", $xlSum, "0")
    )

    $wb.Worksheets.Item("README").Activate()
    $xl.CalculateFull()
    $wb.SaveAs($dst, 51)
    $wb.Close($false)
    "saved $dst"
}
finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
