#requires -Version 5.1
<#
.SYNOPSIS
Creates native legacy binary Office fixtures and captures read-only COM observations.
.EXAMPLE
./Build/New-LegacyOfficeOracle.ps1 -OutputDirectory ./artifacts/legacy-office
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
$processes = [ordered]@{
    WINWORD = $env:OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION
    EXCEL = $env:OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION
    POWERPNT = $env:OFFICEIMO_RUN_LEGACY_PPT_COM_VALIDATION
}
foreach ($process in $processes.Keys) {
    if ($processes[$process] -ne '1') { continue }
    if (Get-Process $process -ErrorAction SilentlyContinue) {
        throw "$process is already running. Generate fixtures in an otherwise idle Office session."
    }
}

$root = (New-Item -ItemType Directory -Force -Path $OutputDirectory).FullName
$image = Join-Path $root 'swatch.png'
Add-Type -AssemblyName System.Drawing
$bitmap = [Drawing.Bitmap]::new(32, 24)
try {
    for ($x = 0; $x -lt $bitmap.Width; $x++) {
        $color = if ($x -lt 12) { [Drawing.Color]::CornflowerBlue } else { [Drawing.Color]::Orange }
        for ($y = 0; $y -lt $bitmap.Height; $y++) {
            $bitmap.SetPixel($x, $y, $color)
        }
    }
    $bitmap.Save($image, [Drawing.Imaging.ImageFormat]::Png)
} finally {
    $bitmap.Dispose()
}

$manifest = [ordered]@{}

if ($env:OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION -eq '1') {
    [string]$path = [IO.Path]::Combine($root, 'Workshop.doc')
    $noSave = 0
    $word = New-Object -ComObject Word.Application
    try {
        $word.AutomationSecurity = 3
        $word.DisplayAlerts = 0
        $document = $word.Documents.Add()
        try {
            $document.RemovePersonalInformation = $true
            $document.Content.Text = 'Workshop inventory' + [char]13
            $end = $document.Range($document.Content.End - 1, $document.Content.End - 1)
            $table = $document.Tables.Add($end, 2, 2)
            $table.Cell(1, 1).Range.Text = 'Material'
            $table.Cell(1, 2).Range.Text = 'Quantity'
            $table.Cell(2, 1).Range.Text = 'Birch'
            $table.Cell(2, 2).Range.Text = '17'
            $end = $document.Range($document.Content.End - 1, $document.Content.End - 1)
            [void]$document.InlineShapes.AddPicture($image, $false, $true, $end)
            $footer = $document.Sections.Item(1).Footers.Item(1).Range
            [void]$footer.Fields.Add($footer, 33)
            $format = 0
            $falseValue = $false
            $empty = ''
            $zero = 0

            $document.SaveAs2([ref]$path, [ref]$format, [ref]$falseValue, [ref]$empty, [ref]$falseValue, [ref]$empty, [ref]$falseValue, [ref]$falseValue, [ref]$falseValue, [ref]$falseValue, [ref]$falseValue, [ref]$zero, [ref]$falseValue, [ref]$falseValue, [ref]$zero, [ref]$falseValue, [ref]$zero)
        } finally {
            $document.Close([ref]$noSave)
        }
        $readOnly = $true
        $no = $false
        $document = $word.Documents.Open([ref]$path, [ref]$no, [ref]$readOnly, [ref]$no)
        try {
            $footer = $document.Sections.Item(1).Footers.Item(1).Range
            $manifest.Word = [ordered]@{
                Version = [string]$word.Version
                Build = (Get-Item (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
                Title = $document.Paragraphs.Item(1).Range.Text.TrimEnd([char]13)
                Table = @(foreach ($cell in $document.Tables.Item(1).Range.Cells) {
                    $cell.Range.Text.TrimEnd([char[]]@(13, 7))
                })
                Pictures = [int]$document.InlineShapes.Count
                FooterField = $footer.Fields.Item(1).Code.Text.Trim()
            }
        } finally {
            $document.Close([ref]$noSave)
        }
    } finally {
        $word.Quit([ref]$noSave)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
}

if ($env:OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION -eq '1') {
    $path = Join-Path $root 'Workshop.xls'
    $excel = New-Object -ComObject Excel.Application
    try {
        $excel.AutomationSecurity = 3
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Add(-4167)
        try {
            $workbook.RemovePersonalInformation = $true
            $sheet = $workbook.Worksheets.Item(1)
            $sheet.Name = 'Inventory'
            $sheet.Range('A1').Value2 = 'Material'
            $sheet.Range('B1').Value2 = 'Quantity'
            $sheet.Range('A2').Value2 = 'Birch'
            $sheet.Range('B2').Value2 = 17.0
            $sheet.Range('A3').Value2 = 'Maple'
            $sheet.Range('B3').Value2 = 5.0
            $sheet.Range('A4').Value2 = 'Total'
            $sheet.Range('B4').Formula = '=SUM(B2:B3)'
            [void]$sheet.Shapes.AddPicture($image, 0, -1, 0, 100, 32, 24)
            $chart = $sheet.ChartObjects().Add(150, 15, 225, 125).Chart
            $chart.ChartType = 51
            $chart.SetSourceData($sheet.Range('A1:B3'))
            $chart.HasTitle = $true
            $chart.ChartTitle.Text = 'Workshop stock'
            $excel.CalculateFullRebuild()
            $workbook.SaveAs($path, 56)
        } finally {
            $workbook.Close($false)
        }
        $workbook = $excel.Workbooks.Open($path, 0, $true)
        try {
            $sheet = $workbook.Worksheets.Item(1)
            $manifest.Excel = [ordered]@{
                Version = [string]$excel.Version
                Build = (Get-Item (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
                Sheet = $sheet.Name
                Material = $sheet.Range('A2').Value2
                Quantity = [int]$sheet.Range('B2').Value2
                Formula = $sheet.Range('B4').Formula.TrimStart('=')
                Result = [int]$sheet.Range('B4').Value2
                ChartTitle = $sheet.ChartObjects(1).Chart.ChartTitle.Text
                Pictures = @($sheet.Shapes | Where-Object Type -eq 13).Count
            }
        } finally {
            $workbook.Close($false)
        }
    } finally {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
}

if ($env:OFFICEIMO_RUN_LEGACY_PPT_COM_VALIDATION -eq '1') {
    $path = Join-Path $root 'Workshop.ppt'
    $powerPoint = New-Object -ComObject PowerPoint.Application
    try {
        $powerPoint.AutomationSecurity = 3
        $presentation = $powerPoint.Presentations.Add(0)
        try {
            $presentation.RemovePersonalInformation = 1
            $slide = $presentation.Slides.Add(1, 12)
            $title = $slide.Shapes.AddTextbox(1, 30, 25, 300, 30)
            $title.TextFrame.TextRange.Text = 'Workshop inventory'
            $table = $slide.Shapes.AddTable(2, 2, 30, 75, 220, 95).Table
            $table.Cell(1, 1).Shape.TextFrame.TextRange.Text = 'Material'
            $table.Cell(1, 2).Shape.TextFrame.TextRange.Text = 'Quantity'
            $table.Cell(2, 1).Shape.TextFrame.TextRange.Text = 'Birch'
            $table.Cell(2, 2).Shape.TextFrame.TextRange.Text = '17'
            [void]$slide.Shapes.AddPicture($image, 0, -1, 400, 90, 32, 24)
            $slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = 'Counted at the workshop'
            $presentation.SaveAs($path, 1, 0)
        } finally {
            $presentation.Close()
        }
        $presentation = $powerPoint.Presentations.Open($path, -1, 0, 0)
        try {
            $slide = $presentation.Slides.Item(1)
            $table = $slide.Shapes.Item(2).Table
            $manifest.PowerPoint = [ordered]@{
                Version = [string]$powerPoint.Version
                Build = (Get-Item (Join-Path $powerPoint.Path 'POWERPNT.EXE')).VersionInfo.FileVersion
                Title = $slide.Shapes.Item(1).TextFrame.TextRange.Text
                Table = @(foreach ($row in 1, 2) {
                    foreach ($column in 1, 2) {
                        $table.Cell($row, $column).Shape.TextFrame.TextRange.Text
                    }
                })
                Notes = $slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text
                Pictures = @($slide.Shapes | Where-Object Type -eq 13).Count
            }
        } finally {
            $presentation.Close()
        }
    } finally {
        $powerPoint.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($powerPoint)
    }
}

$manifest | ConvertTo-Json -Depth 4 | Set-Content -Encoding ASCII (Join-Path $root 'observations.json')
