#Requires -Version 5.1
<#
.SYNOPSIS
Creates Excel-authored XLSX snapshots of iterative calculation over circular formulas.

.DESCRIPTION
Starts a new hidden Excel automation process, verifies that it is not an existing
user instance, and builds each case in its own new workbook. Every case runs in
Manual calculation with CalculateBeforeSave disabled, so the only calculation
passes are formula entry and the explicit Calculate or CalculateFullRebuild calls
listed in observations.json. Every XLSX is an unmodified Workbook.SaveCopyAs result.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Windows desktop Excel is required.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Run with -STA.' }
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

$xlManual = -4135
$missing = [Reflection.Missing]::Value

function Read-Part($zip, [string] $name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Attributes($node) {
    $values = [ordered]@{}
    if ($null -ne $node) { foreach ($attribute in $node.Attributes) { $values[$attribute.Name] = $attribute.Value } }
    $values
}

function Inspect-Package([string] $path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $workbookXml = Read-Part $zip 'xl/workbook.xml'
        $ns = [Xml.XmlNamespaceManager]::new($workbookXml.NameTable)
        $ns.AddNamespace('s', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $relNs = [Xml.XmlNamespaceManager]::new($rels.NameTable)
        $relNs.AddNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $sheets = [ordered]@{}
        foreach ($sheet in $workbookXml.SelectNodes('/s:workbook/s:sheets/s:sheet', $ns)) {
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $target = $rels.SelectSingleNode("/p:Relationships/p:Relationship[@Id='$id']", $relNs).GetAttribute('Target')
            $part = 'xl/' + $target.TrimStart('/').Replace('xl/', '')
            $sheetXml = Read-Part $zip $part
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
            $sheets[$sheet.GetAttribute('name')] = [ordered]@{
                sheetId = $sheet.GetAttribute('sheetId')
                part = $part
                cells = $cells
            }
        }
        $chainXml = Read-Part $zip 'xl/calcChain.xml'
        [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            length = (Get-Item -LiteralPath $path).Length
            fileVersion = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:fileVersion', $ns))
            calcPr = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:calcPr', $ns))
            calcChainPresent = $null -ne $chainXml
            calcChain = @(
                if ($chainXml) {
                    foreach ($entry in $chainXml.SelectNodes('/s:calcChain/s:c', $ns)) { Read-Attributes $entry }
                }
            )
            sheets = $sheets
        }
    } finally { $zip.Dispose() }
}

function Get-Cell([string] $reference) {
    $sheetName, $address = $reference.Split('!')
    $sheet = $script:book.Worksheets.Item($sheetName)
    $sheet.Range($address)
}

function Read-Cell([string] $reference) {
    $cell = Get-Cell $reference
    $value = $cell.Value2
    $isError = $value -is [int]
    [ordered]@{
        value2 = $value
        clrType = $(if ($null -eq $value) { $null } else { $value.GetType().Name })
        isError = $isError
        text = $(if ($isError) { [string] $cell.Text } else { $null })
        formula = $(if ($cell.HasFormula) { [string] $cell.Formula } else { $null })
    }
}

function Read-State {
    $cells = [ordered]@{}
    foreach ($reference in $script:tracked) { $cells[$reference] = Read-Cell $reference }
    [ordered]@{
        calculationMode = [int] $excel.Calculation
        calculationState = [int] $excel.CalculationState
        iteration = [bool] $excel.Iteration
        maxIterations = [int] $excel.MaxIterations
        maxChange = [double] $excel.MaxChange
        calculateBeforeSave = [bool] $excel.CalculateBeforeSave
        cells = $cells
    }
}

function Assert-Settings($case) {
    if ($excel.Calculation -ne $xlManual) { throw "$($case.name): calculation is not Manual." }
    if ($excel.CalculateBeforeSave) { throw "$($case.name): CalculateBeforeSave is enabled." }
    if ([bool] $excel.Iteration -ne [bool] $case.iteration) { throw "$($case.name): iteration setting differs." }
    if ($excel.MaxIterations -ne $case.maxIterations) { throw "$($case.name): MaxIterations differs." }
    if ([double] $excel.MaxChange -ne [double] $case.maxChange) { throw "$($case.name): MaxChange differs." }
}

function Set-CaseSettings($case) {
    $excel.Calculation = $xlManual
    $excel.CalculateBeforeSave = $false
    $excel.Iteration = [bool] $case.iteration
    $excel.MaxIterations = [int] $case.maxIterations
    $excel.MaxChange = [double] $case.maxChange
    Assert-Settings $case
}

function Invoke-Step($case, [object[]] $step, [int] $index) {
    $kind = $step[0]
    $record = [ordered]@{ index = $index; operation = $kind }
    switch ($kind) {
        'value' { $record.target = $step[1]; $record.argument = $step[2]; (Get-Cell $step[1]).Value2 = $step[2] }
        'formula' { $record.target = $step[1]; $record.argument = $step[2]; (Get-Cell $step[1]).Formula = $step[2] }
        'calculate' { $excel.Calculate() }
        'rebuild' { $excel.CalculateFullRebuild() }
        'save' {
            $file = "$($case.name)-$($step[1]).xlsx"
            $record.file = $file
            Assert-Settings $case
            $before = Read-State
            $script:book.SaveCopyAs((Join-Path $destination $file))
            $record.beforeSave = $before
            $record.afterSave = Read-State
            $record.package = Inspect-Package (Join-Path $destination $file)
            return $record
        }
        default { throw "Unknown step $kind" }
    }
    Assert-Settings $case
    $record.after = Read-State
    $record
}

function Invoke-Case($case) {
    $script:book = $books.Add(-4167)  # xlWBATWorksheet
    $script:tracked = $case.tracked
    try {
        $script:book.RemovePersonalInformation = $true
        $first = $script:book.Worksheets.Item(1)
        $first.Name = 'Sheet1'
        if ($case.sheets -gt 1) {
            $second = $script:book.Worksheets.Add($missing, $first)
            $second.Name = 'Sheet2'
        }
        Set-CaseSettings $case
        $log = @()
        $index = 0
        foreach ($step in $case.steps) {
            $index++
            Write-Host ("{0} #{1} {2}" -f $case.name, $index, ($step -join ' '))
            $log += Invoke-Step $case $step $index
        }
        [ordered]@{
            name = $case.name
            family = $case.family
            scenario = $case.scenario
            iteration = $case.iteration
            maxIterations = $case.maxIterations
            maxChange = $case.maxChange
            sheetsInWorkbook = $case.sheets
            steps = $log
        }
    } finally {
        $script:book.Close($false)
        $script:book = $null
    }
}

function Invoke-Reopen($case) {
    # The control workbook stays open, so Excel keeps the application settings set
    # here rather than adopting the opened file's calcPr.
    Set-CaseSettings $case
    $script:tracked = $case.tracked
    $script:book = $books.Open((Join-Path $destination $case.inputFile), 0, $true)
    try {
        Assert-Settings $case
        $afterOpen = Read-State
        $excel.Calculate()
        Assert-Settings $case
        $afterCalculate = Read-State
        $file = "$($case.name)-expected.xlsx"
        $script:book.SaveCopyAs((Join-Path $destination $file))
        [ordered]@{
            name = $case.name
            inputFile = $case.inputFile
            maxIterations = $case.maxIterations
            maxChange = $case.maxChange
            sequence = @('open read-only', 'calculate', "save $file")
            afterOpen = $afterOpen
            afterCalculate = $afterCalculate
            afterSave = Read-State
            file = $file
            package = Inspect-Package (Join-Path $destination $file)
        }
    } finally {
        $script:book.Close($false)
        $script:book = $null
    }
}

# Case catalogue -------------------------------------------------------------
# Each family supplies inputs entered as zero, the formulas (in entry order), and the
# input values used afterwards. Scenarios:
#   zero  - formulas entered over zero inputs; inputs changed with no calculation;
#           save "source"; one explicit recalculation; save "expected".
#   warm  - as zero, then one Calculate and a save of "warm"; inputs changed
#           again; save "source"; one explicit recalculation; save "expected".
$families = [ordered]@{
    'half' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1')
        zero = @(, @('Sheet1!C1', 0)); formulas = @(@('Sheet1!A1', '=(A1+C1)/2'), @('Sheet1!B1', '=A1*2'))
        first = @(, @('Sheet1!C1', 16)); second = @(, @('Sheet1!C1', 32))
    }
    'divergent' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1')
        zero = @(); formulas = @(@('Sheet1!A1', '=A1+1'), @('Sheet1!B1', '=A1*10'))
        first = @(); second = @()
    }
    'oscillation' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1')
        zero = @(, @('Sheet1!C1', 0)); formulas = @(@('Sheet1!A1', '=C1-A1'), @('Sheet1!B1', '=A1*2'))
        first = @(, @('Sheet1!C1', 10)); second = @(, @('Sheet1!C1', 4))
    }
    'error-sticky' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1', 'Sheet1!D1')
        zero = @(@('Sheet1!C1', 0), @('Sheet1!D1', 1)); formulas = @(@('Sheet1!A1', '=A1+C1/D1'), @('Sheet1!B1', '=A1*2'))
        first = @(@('Sheet1!C1', 1), @('Sheet1!D1', 0)); second = @(, @('Sheet1!D1', 1))
    }
    'error-recover' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1', 'Sheet1!D1')
        zero = @(@('Sheet1!C1', 0), @('Sheet1!D1', 1)); formulas = @(@('Sheet1!A1', '=IFERROR(A1,0)+C1/D1'), @('Sheet1!B1', '=A1*2'))
        first = @(@('Sheet1!C1', 1), @('Sheet1!D1', 0)); second = @(, @('Sheet1!D1', 1))
    }
    'pair-ab' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1', 'Sheet1!D1', 'Sheet1!E1')
        zero = @(@('Sheet1!C1', 0), @('Sheet1!D1', 0))
        formulas = @(@('Sheet1!A1', '=B1/2+C1'), @('Sheet1!B1', '=A1/4+D1'), @('Sheet1!E1', '=A1+B1'))
        first = @(@('Sheet1!C1', 8), @('Sheet1!D1', 2)); second = @(, @('Sheet1!C1', 16))
    }
    'pair-ba' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1', 'Sheet1!D1', 'Sheet1!E1')
        zero = @(@('Sheet1!C1', 0), @('Sheet1!D1', 0))
        formulas = @(@('Sheet1!B1', '=A1/4+D1'), @('Sheet1!A1', '=B1/2+C1'), @('Sheet1!E1', '=A1+B1'))
        first = @(@('Sheet1!C1', 8), @('Sheet1!D1', 2)); second = @(, @('Sheet1!C1', 16))
    }
    'cross-sheet' = @{
        sheets = 2; tracked = @('Sheet1!A1', 'Sheet2!A1', 'Sheet1!C1', 'Sheet2!D1', 'Sheet1!E1')
        zero = @(@('Sheet1!C1', 0), @('Sheet2!D1', 0))
        formulas = @(@('Sheet1!A1', '=Sheet2!A1/2+C1'), @('Sheet2!A1', '=Sheet1!A1/4+D1'), @('Sheet1!E1', '=A1+Sheet2!A1'))
        first = @(@('Sheet1!C1', 8), @('Sheet2!D1', 2)); second = @(, @('Sheet1!C1', 16))
    }
    'two-groups' = @{
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!C1', 'Sheet1!E1', 'Sheet1!G1', 'Sheet1!H1')
        zero = @(@('Sheet1!C1', 0), @('Sheet1!G1', 0))
        formulas = @(@('Sheet1!A1', '=(A1+C1)/2'), @('Sheet1!E1', '=E1*0.9+G1*0.1'), @('Sheet1!H1', '=A1+E1'))
        first = @(@('Sheet1!C1', 16), @('Sheet1!G1', 16)); second = @(, @('Sheet1!C1', 32))
    }
}

function New-Steps($family, [string] $scenario, [string] $recalc) {
    $steps = [Collections.Generic.List[object]]::new()
    foreach ($v in $family.zero) { $steps.Add(@('value', $v[0], $v[1])) }
    foreach ($f in $family.formulas) { $steps.Add(@('formula', $f[0], $f[1])) }
    if ($scenario -eq 'zero') {
        foreach ($v in $family.first) { $steps.Add(@('value', $v[0], $v[1])) }
        $steps.Add(@('save', 'source'))
        $steps.Add(@(, $recalc))
        $steps.Add(@('save', 'expected'))
    } else {
        foreach ($v in $family.first) { $steps.Add(@('value', $v[0], $v[1])) }
        $steps.Add(@(, 'calculate'))
        $steps.Add(@('save', 'warm'))
        foreach ($v in $family.second) { $steps.Add(@('value', $v[0], $v[1])) }
        $steps.Add(@('save', 'source'))
        $steps.Add(@(, $recalc))
        $steps.Add(@('save', 'expected'))
    }
    , $steps.ToArray()
}

$cases = [Collections.Generic.List[object]]::new()
foreach ($familyName in $families.Keys) {
    $family = $families[$familyName]
    foreach ($count in 1, 2, 100) {
        foreach ($scenario in 'zero', 'warm') {
            $cases.Add(@{
                name = "$familyName-$scenario-count$count"; family = $familyName; scenario = $scenario
                iteration = $true; maxIterations = $count; maxChange = 0.001
                sheets = $family.sheets; tracked = $family.tracked
                steps = New-Steps $family $scenario 'calculate'
            })
        }
    }
}
foreach ($familyName in 'half', 'pair-ab', 'cross-sheet') {
    $family = $families[$familyName]
    foreach ($scenario in 'zero', 'warm') {
        $cases.Add(@{
            name = "$familyName-$scenario-count1-rebuild"; family = $familyName; scenario = $scenario
            iteration = $true; maxIterations = 1; maxChange = 0.001
            sheets = $family.sheets; tracked = $family.tracked
            steps = New-Steps $family $scenario 'rebuild'
        })
    }
}
# Maximum Change boundaries: A1 moves by 4, 2, 1, 0.5 ... toward C1 = 8 from zero.
# With B1 = A1*2 present, B1 moves by 8, 4, 2, 1 ...
$alone = @{ zero = @(, @('Sheet1!C1', 0)); formulas = @(, @('Sheet1!A1', '=(A1+C1)/2')); first = @(, @('Sheet1!C1', 8)); second = @() }
$withB = @{ zero = @(, @('Sheet1!C1', 0)); formulas = @(@('Sheet1!A1', '=(A1+C1)/2'), @('Sheet1!B1', '=A1*2')); first = @(, @('Sheet1!C1', 8)); second = @() }
foreach ($threshold in @(@('alone', $alone, 1.1, 'limit1p1'), @('alone', $alone, 1, 'limit1'), @('alone', $alone, 0.75, 'limit0p75'),
                         @('with-b1', $withB, 2.2, 'limit2p2'), @('with-b1', $withB, 2, 'limit2'), @('with-b1', $withB, 1.1, 'limit1p1'))) {
    $cases.Add(@{
        name = "threshold-$($threshold[0])-$($threshold[3])"; family = "threshold-$($threshold[0])"; scenario = 'zero'
        iteration = $true; maxIterations = 100; maxChange = $threshold[2]
        sheets = 1; tracked = @('Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1')
        steps = New-Steps $threshold[1] 'zero' 'calculate'
    })
}
$cases.Add(@{
    name = 'half-zero-iteration-disabled'; family = 'half'; scenario = 'zero'
    iteration = $false; maxIterations = 100; maxChange = 0.001
    sheets = 1; tracked = $families['half'].tracked
    steps = New-Steps $families['half'] 'zero' 'calculate'
})
$reopenCases = @(
    foreach ($name in 'half-warm-count1', 'pair-ab-warm-count1', 'cross-sheet-warm-count1', 'two-groups-warm-count100') {
        $source = $cases | Where-Object { $_.name -eq $name }
        @{ name = "reopen-$name"; inputFile = "$name-source.xlsx"; iteration = $true
           maxIterations = $source.maxIterations; maxChange = $source.maxChange; tracked = $source.tracked }
    }
)

# Excel session ----------------------------------------------------------------
$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$books = $null
$control = $null
$owned = $false
$original = $null
$script:book = $null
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

    # Keep one empty workbook open so each case can switch to Manual before formula
    # entry and so reopened files do not supply the application settings.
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
    $results = @(foreach ($case in $cases) { Invoke-Case $case })
    $reopened = @(foreach ($case in $reopenCases) { Invoke-Reopen $case })
    [ordered]@{ excel = $identity; cases = $results; reopened = $reopened } |
        ConvertTo-Json -Depth 30 | Set-Content -LiteralPath (Join-Path $destination 'observations.json') -Encoding UTF8
    Write-Host "Cases: $($results.Count); reopened: $($reopened.Count); files: $((Get-ChildItem -LiteralPath $destination -Filter *.xlsx).Count)"
} finally {
    try {
        if ($null -ne $script:book) { $script:book.Close($false) }
        if ($owned -and $original) {
            foreach ($name in 'MaxChange', 'MaxIterations', 'Iteration', 'Calculation', 'CalculateBeforeSave', 'EnableEvents', 'DisplayAlerts') {
                $excel.$name = $original[$name]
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
                $control = $books = $excel = $null
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
                [GC]::Collect()
                if ($excelProcess -ne 0) {
                    $process = Get-Process -Id $excelProcess -ErrorAction SilentlyContinue
                    if ($process -and -not $process.WaitForExit(30000)) {
                        Write-Warning "Owned Excel PID $excelProcess did not exit; stopping it."
                        Stop-Process -Id $excelProcess -Force
                    }
                    Write-Host "Owned Excel PID $excelProcess closed."
                }
            }
        }
    }
}
