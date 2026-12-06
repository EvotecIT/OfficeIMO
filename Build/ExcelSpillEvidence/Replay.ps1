#Requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $directory) {
    if (!(Test-Path -LiteralPath $directory -PathType Container) -or
        (Get-ChildItem -LiteralPath $directory -Force | Select-Object -First 1)) {
        throw 'Use an empty output directory to preserve previous native originals.'
    }
} else {
    [void][IO.Directory]::CreateDirectory($directory)
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelSpillReplayWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
}
'@

function Read-PackageXml($Package, [string] $Part) {
    $reader = [IO.StreamReader]::new($Package.GetEntry($Part).Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-SavedWorkbook([string] $Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $workbook = Read-PackageXml $zip 'xl/workbook.xml'
        $relationships = Read-PackageXml $zip 'xl/_rels/workbook.xml.rels'
        $sheetData = foreach ($sheet in $workbook.SelectNodes('//*[local-name()="sheet"]')) {
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $link = $relationships.DocumentElement.ChildNodes | Where-Object { $_.Id -ceq $id }
            $part = [uri]::new([uri]'https://xlsx.invalid/xl/workbook.xml', [string]$link.Target).AbsolutePath.TrimStart('/')
            $document = Read-PackageXml $zip $part
            $cells = foreach ($cell in $document.SelectNodes('//*[local-name()="sheetData"]/*/*[local-name()="c"]')) {
                $formula = $cell.SelectSingleNode('*[local-name()="f"]')
                $value = $cell.SelectSingleNode('*[local-name()="v"]')
                [ordered]@{
                    address = $cell.GetAttribute('r')
                    cellType = $(if ($cell.HasAttribute('t')) { $cell.GetAttribute('t') } else { $null })
                    cellMetadataIndex = $(if ($cell.HasAttribute('cm')) { $cell.GetAttribute('cm') } else { $null })
                    formula = $(if ($formula) { $formula.InnerText } else { $null })
                    formulaType = $(if ($formula -and $formula.HasAttribute('t')) { $formula.GetAttribute('t') } else { $null })
                    formulaRef = $(if ($formula -and $formula.HasAttribute('ref')) { $formula.GetAttribute('ref') } else { $null })
                    cachedValue = $(if ($value) { $value.InnerText } else { $null })
                }
            }
            [ordered]@{ name = $sheet.name; part = $part; cells = @($cells) }
        }
        [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
            sheets = @($sheetData)
            metadataXml = $(if ($zip.GetEntry('xl/metadata.xml')) {
                (Read-PackageXml $zip 'xl/metadata.xml').DocumentElement.OuterXml
            } else { $null })
        }
    } finally { $zip.Dispose() }
}

function New-OrderedWorkbook($Excel) {
    # xlWBATWorksheet creates exactly one sheet regardless of user preferences.
    $book = $Excel.Workbooks.Add(-4167)
    $dependents = $book.Worksheets.Item(1)
    $dependents.Name = 'Dependents'
    $source = $book.Worksheets.Add([Type]::Missing, $dependents)
    $source.Name = 'Source'
    $book.RemovePersonalInformation = $true
    $book
}

function Get-CellObservation($Sheet, [string] $Address) {
    $cell = $Sheet.Range($Address)
    $hasSpill = [bool]$cell.HasSpill
    $anchor = $null
    $extent = $null
    if ($hasSpill) {
        $anchor = $cell.SpillParent.Address()
        $extent = $Sheet.Range($anchor).SpillingToRange.Address()
    }
    [ordered]@{
        address = $Address
        formula2 = $(if ($cell.HasFormula) { [string]$cell.Formula2 } else { $null })
        value2 = $cell.Value2
        hasSpill = $hasSpill
        spillParent = $anchor
        spillingToRange = $extent
    }
}

function Save-Observation($Excel, $Book, [string] $Name, [string[]] $SourceCells, [switch] $Copy) {
    Write-Host "Capturing $Name"
    $Excel.CalculateFullRebuild()
    if ($Excel.CalculationState -ne 0) { throw 'Excel calculation is still pending.' }
    $source = $Book.Worksheets.Item('Source')
    $dependents = $Book.Worksheets.Item('Dependents')
    $path = Join-Path $directory $Name
    $observation = [ordered]@{
        filename = $Name
        saveMethod = $(if ($Copy) { 'SaveCopyAs' } else { 'SaveAs (xlOpenXMLWorkbook)' })
        worksheetOrder = @(1..$Book.Worksheets.Count | ForEach-Object { $Book.Worksheets.Item($_).Name })
        dependents = @(Get-CellObservation $dependents 'A1')
        source = @($SourceCells | ForEach-Object { Get-CellObservation $source $_ })
    }
    if ($Copy) { $Book.SaveCopyAs($path) } else { $Book.SaveAs($path, 51) }
    $observation
}

$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$book = $null
$ownsExcel = $false
[uint32]$excelProcessId = 0
try {
    $excel = New-Object -ComObject Excel.Application
    [void][ExcelSpillReplayWindow]::GetWindowThreadProcessId([IntPtr]([int64]$excel.Hwnd), [ref]$excelProcessId)
    if (!$excelProcessId -or $existing -contains $excelProcessId) {
        throw 'COM did not supply a fresh Excel process.'
    }
    $ownsExcel = $true
    $excel.DisplayAlerts = $false
    $process = Get-Process -Id $excelProcessId
    $producer = [ordered]@{
        application = 'Microsoft Excel desktop COM'
        version = [string]$excel.Version
        build = [string]$excel.Build
        executableVersion = $process.FileVersion
        officePlatform = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).Platform
        operatingSystem = [Environment]::OSVersion.Version.ToString()
        culture = (Get-Culture).Name
    }

    $book = New-OrderedWorkbook $excel
    $excel.Calculation = -4135 # xlCalculationManual
    $source = $book.Worksheets.Item('Source')
    $dependents = $book.Worksheets.Item('Dependents')
    $source.Range('A1').Formula2 = '=SEQUENCE(2,1,SUM(B1#)+10)'
    $source.Range('B1').Formula2 = '=SEQUENCE(2,1,D1+1)'
    $dependents.Range('A1').Formula2 = '=SUM(Source!A1#)'
    $dependencyCells = @('A1', 'A2', 'B1', 'B2', 'C1', 'D1')
    $blank = Save-Observation $excel $book '01-dependency-blank.xlsx' $dependencyCells

    $source.Range('C1').Formula2 = '=SEQUENCE(1,2,20)'
    $child = Save-Observation $excel $book '02-dependency-spill-child.xlsx' $dependencyCells -Copy
    $book.Close($false)
    $book = $null

    $book = New-OrderedWorkbook $excel
    $excel.Calculation = -4135
    $source = $book.Worksheets.Item('Source')
    $dependents = $book.Worksheets.Item('Dependents')
    $source.Range('G1').Value2 = [double]3
    $source.Range('A1').Formula2 = '=SEQUENCE(G1)'
    $source.Range('C1').Formula2 = '=TOROW(A1:A3,1)'
    $dependents.Range('A1').Formula2 = '=SUM(Source!C1#)'
    $reshapeCells = @('A1', 'A2', 'A3', 'C1', 'D1', 'E1', 'G1')
    $before = Save-Observation $excel $book '03-reshape-before.xlsx' $reshapeCells

    $source.Range('G1').Value2 = [double]1
    $after = Save-Observation $excel $book '04-reshape-after.xlsx' $reshapeCells -Copy
    $book.Close($false)
    $book = $null

    $observations = @($blank, $child, $before, $after)
    foreach ($observation in $observations) {
        $observation.savedXml = Read-SavedWorkbook (Join-Path $directory $observation.filename)
    }
    $report = [ordered]@{
        producer = $producer
        capturedUtc = [DateTime]::UtcNow.ToString('o')
        calculation = 'Manual entry and CalculateFullRebuild before each native save'
        workbooks = $observations
    }
    $report | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $directory 'observations.json') -Encoding UTF8
} finally {
    try {
        if ($book) { $book.Close($false) }
    } finally {
        try {
            if ($ownsExcel) { $excel.Quit() }
        } finally {
            $source = $null
            $dependents = $null
            $book = $null
            if ($excel) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
            $excel = $null
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}
