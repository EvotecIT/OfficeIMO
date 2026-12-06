#requires -Version 5.1
<#
.SYNOPSIS
Creates an Excel-converted chart oracle pair and a binary workbook for unsupported charts.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
if ($env:OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION -ne '1') {
    throw 'Set OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION=1 to run desktop Excel.'
}
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw 'Run in a session without an existing Excel process.'
}
$root = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$binary = Join-Path $root 'WorkshopCharts.xls'
$modern = Join-Path $root 'WorkshopCharts.xlsx'
$limits = Join-Path $root 'WorkshopChartLimits.xls'
$excel = New-Object -ComObject Excel.Application
try {
    $excel.AutomationSecurity = 3
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add(-4167)
    try {
        $book.RemovePersonalInformation = $true
        $types = [ordered]@{ Column = 51; Bar = 57; Line = 4; Pie = 5; Scatter = -4169; Area = 1; Combination = 51 }
        foreach ($label in $types.Keys) {
            $sheet = if ($label -eq 'Column') { $book.Worksheets.Item(1) } else {
                $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
            }
            $sheet.Name = $label
            $sheet.Range('A1').Value2 = 'Station'
            $sheet.Range('B1').Value2 = 'Birch'
            $sheet.Range('C1').Value2 = 'Maple'
            for ($row = 2; $row -le 5; $row++) {
                if ($label -eq 'Scatter') {
                    $sheet.Range("A$row").Value2 = [double]($row * 2)
                } else {
                    $sheet.Range("A$row").Value2 = "Station $row"
                }
                $sheet.Range("B$row").Value2 = [double]($row * $row)
                $sheet.Range("C$row").Value2 = [double]($row * 3)
            }
            $chart = $sheet.ChartObjects().Add(180, 22, 380, 240).Chart
            $chart.ChartType = $types[$label]
            $width = if ($label -eq 'Pie') { 'B' } else { 'C' }
            $chart.SetSourceData($sheet.Range('A1:' + $width + '5'), 2)
            if ($label -eq 'Combination') {
                $chart.SeriesCollection(2).ChartType = 4
                $chart.SeriesCollection(2).AxisGroup = 2
            }
            $chart.HasTitle = $true
            $chart.ChartTitle.Text = "$label stock"
            $chart.HasLegend = $true
            $chart.Legend.Position = -4152
            if ($label -eq 'Area') {
                $sheet.Rows.Item(4).Hidden = $true
                $chart.PlotVisibleOnly = $false
                $chart.DisplayBlanksAs = 2
            }
            if ($label -eq 'Column' -or $label -eq 'Bar') {
                $chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = 0xD28635
                $chart.Axes(2).MinimumScale = 0
                $chart.Axes(2).MaximumScale = 36
                $chart.Axes(2).MajorUnit = 6
            }
        }
        $book.SaveAs($binary, 56)
    } finally {
        $book.Close($false)
    }
    $book = $excel.Workbooks.Open($binary, 0, $true)
    try {
        $book.SaveAs($modern, 51)
    } finally {
        $book.Close($false)
    }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $book.RemovePersonalInformation = $true
        $bubble = $book.Worksheets.Item(1)
        $bubble.Name = 'Bubble'
        $logarithmic = $book.Worksheets.Add([Type]::Missing, $bubble)
        $logarithmic.Name = 'Logarithmic'
        foreach ($sheet in @($bubble, $logarithmic)) {
            $sheet.Range('A1').Value2 = 'Station'
            $sheet.Range('B1').Value2 = 'Stock'
            $sheet.Range('C1').Value2 = 'Pallets'
            for ($row = 2; $row -le 5; $row++) {
                $sheet.Range("A$row").Value2 = [double]($row * 2)
                $sheet.Range("B$row").Value2 = [double]($row * $row)
                $sheet.Range("C$row").Value2 = [double]($row * 3)
            }
            $chart = $sheet.ChartObjects().Add(180, 22, 380, 240).Chart
            if ($sheet.Name -eq 'Bubble') {
                $chart.ChartType = 15
                $chart.SetSourceData($sheet.Range('A1:C5'), 2)
            } else {
                $chart.ChartType = -4169
                $chart.SetSourceData($sheet.Range('A1:B5'), 2)
                $chart.Axes(2).ScaleType = -4133
            }
        }
        $book.SaveAs($limits, 56)
    } finally {
        $book.Close($false)
    }

    [ordered]@{
        Application = 'Microsoft Excel'
        Version = [string]$excel.Version
        Build = (Get-Item (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        Procedure = 'SaveAs BIFF8, close, reopen read-only, SaveAs XLSX. Save a separate BIFF8 workbook with bubble and logarithmic charts.'
        XlsSha256 = (Get-FileHash -LiteralPath $binary).Hash.ToLowerInvariant()
        XlsxSha256 = (Get-FileHash -LiteralPath $modern).Hash.ToLowerInvariant()
        LimitsXlsSha256 = (Get-FileHash -LiteralPath $limits).Hash.ToLowerInvariant()
    } | ConvertTo-Json | Set-Content -Encoding ASCII (Join-Path $root 'provenance.json')
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
