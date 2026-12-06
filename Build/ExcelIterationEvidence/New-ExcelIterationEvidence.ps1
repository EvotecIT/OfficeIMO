#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Windows desktop Excel is required.' }
$destination = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) { throw 'Choose a new output directory.' }
$null = New-Item -ItemType Directory -Path $destination
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class ExcelWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
'@

function Read-Part($zip, [string] $name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Attributes($node) {
    $values = [ordered]@{}
    foreach ($attribute in $node.Attributes) { $values[$attribute.Name] = $attribute.Value }
    $values
}

function Inspect-Package([string] $path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $workbookXml = Read-Part $zip 'xl/workbook.xml'
        $ns = [Xml.XmlNamespaceManager]::new($workbookXml.NameTable)
        $ns.AddNamespace('s', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $sheetXml = Read-Part $zip 'xl/worksheets/sheet1.xml'
        $cells = [ordered]@{}
        foreach ($cell in $sheetXml.SelectNodes('//s:sheetData/s:row/s:c', $ns)) {
            $formula = $cell.SelectSingleNode('s:f', $ns)
            $value = $cell.SelectSingleNode('s:v', $ns)
            $cells[$cell.GetAttribute('r')] = [ordered]@{
                typeAttribute = $(if ($cell.HasAttribute('t')) { $cell.GetAttribute('t') } else { $null })
                formula = $(if ($formula) { $formula.InnerText } else { $null })
                value = $(if ($value) { $value.InnerText } else { $null })
            }
        }
        $chainXml = Read-Part $zip 'xl/calcChain.xml'
        [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            fileVersion = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:fileVersion', $ns))
            calcPr = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:calcPr', $ns))
            calcChainPresent = $null -ne $chainXml
            calcChain = @(
                if ($chainXml) {
                    foreach ($entry in $chainXml.SelectNodes('/s:calcChain/s:c', $ns)) {
                        Read-Attributes $entry
                    }
                }
            )
            cells = $cells
        }
    } finally { $zip.Dispose() }
}

function Read-State {
    [ordered]@{
        calculationMode = [int] $excel.Calculation
        calculationState = [int] $excel.CalculationState
        A1 = $a1.Value2
        B1 = $b1.Value2
        C1 = $c1.Value2
    }
}

function Save-Snapshot([string] $file) {
    $path = Join-Path $destination $file
    $before = Read-State
    $book.SaveCopyAs($path)
    [ordered]@{
        file = $file
        beforeSave = $before
        afterSave = Read-State
        package = Inspect-Package $path
    }
}

function Invoke-Case([string] $name, [string] $kind, [int] $count, [double] $change,
                     [double] $initialInput, [double] $newInput, [string] $action, [switch] $A1Only) {
    $sheet = $a1 = $b1 = $c1 = $null
    $book = $books.Add(-4167)  # xlWBATWorksheet
    try {
        $book.RemovePersonalInformation = $true
        $sheet = $book.Worksheets.Item(1)
        $a1 = $sheet.Range('A1')
        $b1 = $sheet.Range('B1')
        $c1 = $sheet.Range('C1')
        $excel.Calculation = -4135  # xlCalculationManual
        $excel.CalculateBeforeSave = $false
        $excel.Iteration = $true
        $excel.MaxIterations = $count
        $excel.MaxChange = $change
        if ($action -eq 'cold-disabled-sheet') { $sheet.EnableCalculation = $false }
        if ($kind -eq 'half') {
            $c1.Value2 = $initialInput
            $a1.Formula = '=(A1+C1)/2'
        } else {
            $a1.Formula = '=A1+1'
        }
        if (-not $A1Only) { $b1.Formula = '=A1*2' }

        $setup = Read-State
        if ($action -like 'auto-*') {
            $excel.Calculation = -4105  # xlCalculationAutomatic
        } elseif ($action -notlike 'cold-*') {
            $excel.Calculate()
        }
        if ($action -eq 'cold-dirty-zero') { $c1.Value2 = $newInput }
        $ready = Read-State
        $source = Save-Snapshot "$name-source.xlsx"

        $beforeAction = Read-State
        $afterEdit = $null
        if ($action -in 'auto-edit', 'auto-edit-freeze', 'manual-calculate', 'manual-rebuild') {
            $c1.Value2 = $newInput
            $afterEdit = Read-State
        }
        switch ($action) {
            'auto-edit-freeze' { $excel.Calculation = -4135 }
            'manual-calculate' { $excel.Calculate() }
            'manual-rebuild' { $excel.CalculateFullRebuild() }
            'auto-unchanged' { $excel.Calculate() }
        }

        $expected = $null
        $unchanged = $null
        if ($action -notlike 'cold-*') {
            $expected = Save-Snapshot "$name-expected.xlsx"
        }
        if ($action -eq 'auto-edit') {
            $excel.Calculate()
            $unchanged = Save-Snapshot "$name-unchanged.xlsx"
        }
        [ordered]@{
            name = $name
            action = $action
            maxIterations = [int] $excel.MaxIterations
            maxChange = [double] $excel.MaxChange
            calculateBeforeSave = [bool] $excel.CalculateBeforeSave
            sheetCalculationEnabled = [bool] $sheet.EnableCalculation
            afterFormulaEntryInManual = $setup
            afterSetup = $ready
            source = $source
            beforeAction = $beforeAction
            afterEdit = $afterEdit
            expected = $expected
            unchangedExplicitCalculateAfterExpected = $unchanged
        }
    } finally {
        $book.Close($false)
        foreach ($object in @($c1, $b1, $a1, $sheet, $book)) {
            if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
        }
    }
}

function Invoke-ReopenCase([string] $name, [string] $inputFile, [bool] $editInput) {
    $sheet = $a1 = $b1 = $c1 = $null
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $false
    $excel.Iteration = $true
    $excel.MaxIterations = 1
    $excel.MaxChange = 0.001
    $book = $books.Open((Join-Path $destination $inputFile), 0, $true)
    try {
        $sheet = $book.Worksheets.Item(1)
        $a1 = $sheet.Range('A1')
        $b1 = $sheet.Range('B1')
        $c1 = $sheet.Range('C1')
        $afterOpen = Read-State
        if ($editInput) { $c1.Value2 = 32.0 }
        $beforeCalculate = Read-State
        $excel.Calculate()
        [ordered]@{
            inputFile = $inputFile
            afterOpen = $afterOpen
            beforeCalculate = $beforeCalculate
            expected = Save-Snapshot "$name-expected.xlsx"
        }
    } finally {
        $book.Close($false)
        foreach ($object in @($c1, $b1, $a1, $sheet, $book)) {
            if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
        }
    }
}

$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$books = $null
$control = $null
$owned = $false
$original = $null
[uint32] $excelProcess = 0
try {
    $excel = New-Object -ComObject Excel.Application
    $null = [ExcelWindow]::GetWindowThreadProcessId([IntPtr] $excel.Hwnd, [ref] $excelProcess)
    if ($excelProcess -eq 0 -or $existing -contains [int] $excelProcess -or $excel.UserControl) {
        throw 'COM did not return a new automation-owned Excel process.'
    }
    $owned = $true
    Write-Host "Owned Excel PID $excelProcess"
    $books = $excel.Workbooks
    if ($excel.Visible -or $books.Count -ne 0) { throw 'Expected a hidden instance with no open workbooks.' }

    # Keep one empty workbook open so each case can start in Manual without
    # inheriting calculation settings from the previous case or a reopened file.
    $control = $books.Add(-4167)
    $original = @{
        DisplayAlerts = $excel.DisplayAlerts
        EnableEvents = $excel.EnableEvents
        Calculation = $excel.Calculation
        CalculateBeforeSave = $excel.CalculateBeforeSave
        Iteration = $excel.Iteration
        MaxIterations = $excel.MaxIterations
        MaxChange = $excel.MaxChange
    }
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $exe = Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')
    $identity = [ordered]@{
        applicationVersion = [string] $excel.Version
        applicationBuild = [string] $excel.Build
        calculationVersion = [int] $excel.CalculationVersion
        exeFileVersion = $exe.VersionInfo.FileVersion
        exeProductVersion = $exe.VersionInfo.ProductVersion
        windowsVersion = [Environment]::OSVersion.Version.ToString()
        uiLanguageLcid = $excel.LanguageSettings.LanguageID(2)
        capturedAtUtc = [DateTime]::UtcNow.ToString('o')
    }
    $cases = @(
        Invoke-Case 'half-auto-count1' half 1 0.001 0 16 auto-edit
        Invoke-Case 'half-auto-count1-freeze' half 1 0.001 0 16 auto-edit-freeze
        Invoke-Case 'half-auto-count2' half 2 0.001 0 16 auto-edit
        Invoke-Case 'half-auto-convergence' half 100 0.001 0 16 auto-edit
        Invoke-Case 'half-alone-delta-above-limit' half 2 3.75 0 8 auto-edit -A1Only
        Invoke-Case 'half-alone-delta-equals-limit' half 2 4 0 8 auto-edit -A1Only
        Invoke-Case 'half-alone-delta-below-limit' half 2 4.25 0 8 auto-edit -A1Only
        Invoke-Case 'half-with-b1-limit4' half 2 4 0 8 auto-edit
        Invoke-Case 'half-with-b1-limit8' half 2 8 0 8 auto-edit
        Invoke-Case 'half-with-b1-limit8p25' half 2 8.25 0 8 auto-edit
        Invoke-Case 'increment-auto-count1' increment 1 0.001 0 0 auto-unchanged
        Invoke-Case 'increment-auto-count2' increment 2 0.001 0 0 auto-unchanged
        Invoke-Case 'half-manual-calculate' half 1 0.001 16 32 manual-calculate
        Invoke-Case 'half-manual-rebuild' half 1 0.001 16 32 manual-rebuild
        Invoke-Case 'half-manual-first-entry' half 1 0.001 32 32 cold-first-entry
        Invoke-Case 'half-manual-dirty-zero' half 1 0.001 0 32 cold-dirty-zero
        Invoke-Case 'half-manual-disabled-sheet' half 1 0.001 32 32 cold-disabled-sheet
    )
    $reopened = @(
        Invoke-ReopenCase 'half-reopen-warm' 'half-manual-calculate-source.xlsx' $true
        Invoke-ReopenCase 'half-reopen-dirty-zero' 'half-manual-dirty-zero-source.xlsx' $false
    )
    [ordered]@{ excel = $identity; cases = $cases; reopened = $reopened } |
        ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $destination 'observations.json') -Encoding UTF8
} finally {
    try {
        if ($owned -and $original) {
            foreach ($name in 'MaxChange', 'MaxIterations', 'Iteration', 'Calculation', 'CalculateBeforeSave', 'EnableEvents', 'DisplayAlerts') {
                $excel.$name = $original[$name]
            }
            foreach ($name in $original.Keys) {
                if ($excel.$name -ne $original[$name]) { throw "Excel setting was not restored: $name" }
            }
        }
    } finally {
        try {
            if ($control) { $control.Close($false) }
        } finally {
            try {
                if ($owned) { $excel.Quit() }
            } finally {
                foreach ($object in @($control, $books, $excel)) {
                    if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
                }
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
            }
        }
    }
}
