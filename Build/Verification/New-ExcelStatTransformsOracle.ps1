<#
.SYNOPSIS
Captures original statistical-transform caches from Windows desktop Excel.
.DESCRIPTION
From PowerShell 7 on Windows with desktop Excel installed, run:
  ./Replay.ps1 -OutputDirectory <new-or-empty-directory>
Read and verify a saved XLSX against the capture report without launching Excel:
  ./Replay.ps1 -VerifyWorkbook <path-to-stat-transforms.xlsx> -Report <path-to-capture.json>

The capture uses a new hidden COM instance, invariant Formula syntax and a single
new worksheet. CalculateFullRebuild runs before SaveAs (format 51). Verification
reads the ZIP/XML package directly. The workbook is never reopened or resaved.
#>
#Requires -Version 7.0
[CmdletBinding(DefaultParameterSetName = 'Capture')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Capture')]
    [string] $OutputDirectory,

    [Parameter(Mandatory, ParameterSetName = 'Verify')]
    [string] $VerifyWorkbook,

    [Parameter(Mandatory, ParameterSetName = 'Verify')]
    [string] $Report
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Get-Bits([double] $Value) {
    [BitConverter]::DoubleToInt64Bits($Value).ToString('X16', $invariant)
}

function Read-Part($Zip, [string] $Name) {
    $entry = $Zip.GetEntry($Name)
    if ($null -eq $entry) { throw "Missing XLSX part $Name." }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() }
    finally { $reader.Dispose() }
}

function Read-Workbook([string] $Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $sheetXml = Read-Part $zip 'xl/worksheets/sheet1.xml'
        $ns = [Xml.XmlNamespaceManager]::new($sheetXml.NameTable)
        $ns.AddNamespace('s', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $strings = Read-Part $zip 'xl/sharedStrings.xml'
        $textValues = @($strings.SelectNodes('/s:sst/s:si', $ns) | ForEach-Object InnerText)
        $cells = @{}
        foreach ($node in $sheetXml.SelectNodes('/s:worksheet/s:sheetData/s:row/s:c', $ns)) {
            $address = $node.GetAttribute('r')
            $type = $node.GetAttribute('t')
            $formula = $node.SelectSingleNode('s:f', $ns)
            $value = $node.SelectSingleNode('s:v', $ns)
            $raw = if ($null -ne $value) { $value.InnerText }
            $decoded = if ($type -eq 's') { $textValues[[int] $raw] }
            $bits = if ($type -in @('', 'n') -and $null -ne $raw) {
                Get-Bits ([double]::Parse($raw, $invariant))
            }

            $cells[$address] = [ordered]@{
                cell = $address
                xmlType = if ($type) { $type }
                formula = if ($null -ne $formula) { $formula.InnerText }
                value = $raw
                text = $decoded
                binary64 = $bits
            }
        }

        $workbookXml = Read-Part $zip 'xl/workbook.xml'
        $calc = $workbookXml.SelectSingleNode('/s:workbook/s:calcPr', $ns)
        $core = Read-Part $zip 'docProps/core.xml'
        foreach ($node in $core.SelectNodes('//*[local-name()="creator" or local-name()="lastModifiedBy"]')) {
            if ($node.InnerText -ne '' -and $node.InnerText -ne 'Microsoft Excel') {
                throw 'The original workbook contains unexpected author metadata.'
            }
        }

        $stream = $zip.GetEntry('xl/worksheets/sheet1.xml').Open()
        try { $sheetSha256 = (Get-FileHash -InputStream $stream).Hash.ToLowerInvariant() }
        finally { $stream.Dispose() }
        @{
            Cells = $cells
            CalculationProperties = $calc.OuterXml
            SheetSha256 = $sheetSha256
        }
    }
    finally { $zip.Dispose() }
}

function Confirm-Case($Cells, $Case) {
    if ($Cells[$Case.labelCell].text -cne $Case.case) {
        throw "Unexpected case label at $($Case.labelCell)."
    }

    $cell = $Cells[$Case.resultCell]
    if ($null -ne $Case.entryError) {
        if ($null -eq $cell -or $null -ne $cell.formula -or $cell.text -cne 'Formula entry rejected') {
            throw "Rejected formula marker differs at $($Case.resultCell)."
        }
        return $null
    }

    if ($null -eq $cell -or $null -eq $cell.formula -or [string]::IsNullOrEmpty($cell.value)) {
        throw "Missing formula/cache at $($Case.resultCell)."
    }
    if ($cell.xmlType -notin @($null, 'n', 'e') -or
        ($cell.xmlType -eq 'e' -and $cell.value -notin @('#NUM!', '#VALUE!', '#N/A', '#DIV/0!', '#REF!'))) {
        throw "Unexpected result type or error token at $($Case.resultCell)."
    }

    $comFormula = $Case.comFormula.Substring(1) -replace '_xlfn\.', ''
    $savedFormula = $cell.formula -replace '_xlfn\.', ''
    if ($savedFormula -cne $comFormula) {
        throw "Unexpected formula at $($Case.resultCell): $($cell.formula)"
    }
    $cell
}

if ($PSCmdlet.ParameterSetName -eq 'Verify') {
    $reference = Get-Content -LiteralPath $Report -Raw | ConvertFrom-Json -AsHashtable
    $digest = (Get-FileHash -LiteralPath $VerifyWorkbook).Hash.ToLowerInvariant()
    if ($digest -cne $reference.workbookSha256) { throw 'Workbook SHA-256 differs from the original capture.' }
    $saved = Read-Workbook (Resolve-Path -LiteralPath $VerifyWorkbook).Path
    if ($saved.SheetSha256 -cne $reference.sheetSha256) { throw 'Worksheet SHA-256 differs from the original capture.' }

    foreach ($case in $reference.cases) {
        $cache = Confirm-Case $saved.Cells $case
        foreach ($key in @('xmlType', 'formula', 'value', 'binary64')) {
            if ($null -ne $cache -and $cache[$key] -cne $case.cache[$key]) {
                throw "Recorded cache field $key differs at $($case.resultCell)."
            }
        }
    }
    foreach ($inputCell in $reference.inputs) {
        $stored = $saved.Cells[$inputCell.cell]
        foreach ($key in @('xmlType', 'formula', 'value', 'text', 'binary64')) {
            if ($null -ne $stored -and $stored[$key] -cne $inputCell.saved[$key]) {
                throw "Recorded input field $key differs at $($inputCell.cell)."
            }
        }
    }
    Write-Output "Verified $($reference.cases.Count) case rows and $($reference.inputs.Count) input controls. SHA-256 $digest"
    return
}

if (-not $IsWindows) { throw 'Capture requires Windows desktop Excel.' }
$directory = New-Item -ItemType Directory -Path $OutputDirectory -Force
$workbookPath = Join-Path $directory.FullName 'stat-transforms.xlsx'
$reportPath = Join-Path $directory.FullName 'capture.json'
if ((Test-Path -LiteralPath $workbookPath) -or (Test-Path -LiteralPath $reportPath)) {
    throw 'Choose an output directory without prior capture files.'
}

$inputs = [ordered]@{
    E2  = @{ Name = 'blank'; Kind = 'blank' }
    E3  = @{ Name = 'numeric text'; Kind = 'text'; Value = '0.5' }
    E4  = @{ Name = 'nonnumeric text'; Kind = 'text'; Value = 'abc' }
    E5  = @{ Name = 'TRUE'; Kind = 'value'; Value = $true }
    E6  = @{ Name = 'FALSE'; Kind = 'value'; Value = $false }
    E7  = @{ Name = '#N/A'; Kind = 'formula'; Value = '=NA()' }
    E8  = @{ Name = '#DIV/0!'; Kind = 'formula'; Value = '=1/0' }
    E9  = @{ Name = '#VALUE!'; Kind = 'formula'; Value = '="abc"+1' }
    E10 = @{ Name = '#REF!'; Kind = 'formula'; Value = '=#REF!' }
    E11 = @{ Name = '1 toward zero'; Kind = 'value'; Value = [BitConverter]::Int64BitsToDouble(0x3FEFFFFFFFFFFFFF) }
    E12 = @{ Name = '-1 toward zero'; Kind = 'value'; Value = -[BitConverter]::Int64BitsToDouble(0x3FEFFFFFFFFFFFFF) }
    E13 = @{ Name = '1 away from zero'; Kind = 'value'; Value = [BitConverter]::Int64BitsToDouble(0x3FF0000000000001) }
    E14 = @{ Name = '-1 away from zero'; Kind = 'value'; Value = -[BitConverter]::Int64BitsToDouble(0x3FF0000000000001) }
    E15 = @{ Name = 'positive zero'; Kind = 'value'; Value = [double] 0 }
    E16 = @{ Name = 'negative zero'; Kind = 'value'; Value = [BitConverter]::Int64BitsToDouble([long]::MinValue) }
    E17 = @{ Name = 'empty string'; Kind = 'formula'; Value = '=""' }
    E18 = @{ Name = 'numeric 0.5'; Kind = 'value'; Value = [double] 0.5 }
}

$cases = [Collections.Generic.List[object]]::new()
function Add-Case([string] $Name, [string] $Formula, [switch] $AllowEntryRejection) {
    $row = $cases.Count + 2
    $cases.Add([ordered]@{
        case = $Name
        submitted = "=$Formula"
        labelCell = "A$row"
        resultCell = "B$row"
        allowEntryRejection = [bool] $AllowEntryRejection
        entryError = $null
        comFormula = $null
        comBinary64 = $null
        cache = $null
    })
}

$argumentsByFunction = [ordered]@{
    FISHER = @('0.5', '-0.5', '0.9', '-0.9', '1', '-1', '1.1', '-1.1', 'E11', 'E12', 'E13', 'E14')
    FISHERINV = @('0.5', '-0.5', '1', '-1', 'E11', 'E12', 'E13', 'E14', '18', '19', '20', '350', '-350', '355', '-355', '1000', '-1000')
    PHI = @('0', '1', '-1', 'E11', 'E12', 'E13', 'E14', '8', '37', '37.5', '37.6', '37.61',
        '37.615', '-37.615', '37.616', '-37.616', '37.62', '37.63',
        '38', '-38', '38.4', '38.45', '38.47', '38.5', '39', '-39', '1000', '-1000')
    GAUSS = @('0.5', '-0.5', '1', '-1', 'E11', 'E12', 'E13', 'E14', '8', '-8', '9', '-9', '1000', '-1000')
}
$tiny = @('0', '-0', 'E15', 'E16', '2^-54', '-(2^-54)', '2^-53', '-(2^-53)', '2^-52', '-(2^-52)',
    '2^-51', '-(2^-51)', '1e-16', '-1e-16', '1e-15', '-1e-15', '1e-20', '-1e-20', '1e-100', '-1e-100')
$coercions = [ordered]@{
    'direct TRUE' = 'TRUE'
    'direct FALSE' = 'FALSE'
    'direct number as text' = '"0.5"'
    'direct invalid text' = '"abc"'
    'direct empty string' = '""'
    'blank reference' = 'E2'
    'numeric text reference' = 'E3'
    'invalid text reference' = 'E4'
    'TRUE reference' = 'E5'
    'FALSE reference' = 'E6'
    'empty string reference' = 'E17'
    'numeric reference' = 'E18'
    'direct #N/A' = '#N/A'
    'direct #DIV/0!' = '#DIV/0!'
    'direct #VALUE!' = '#VALUE!'
    'direct #REF!' = '#REF!'
    '#N/A reference' = 'E7'
    '#DIV/0! reference' = 'E8'
    '#VALUE! reference' = 'E9'
    '#REF! reference' = 'E10'
}
foreach ($fn in $argumentsByFunction.Keys) {
    $arguments = $argumentsByFunction[$fn]
    if ($fn -in @('FISHER', 'GAUSS')) { $arguments += $tiny }
    foreach ($argument in $arguments) { Add-Case "$fn $argument" "$fn($argument)" }
    foreach ($label in $coercions.Keys) { Add-Case "$fn $label" "$fn($($coercions[$label]))" }
    Add-Case "$fn no arguments" "$fn()" -AllowEntryRejection
}

$standardize = [ordered]@{
    'positive' = '12,10,2'
    'negative' = '8,10,2'
    'center' = '10,10,2'
    'negative inputs' = '-8,-10,2'
    'zero divisor' = '12,10,0'
    'negative zero divisor' = '12,10,-0'
    'negative divisor' = '12,10,-2'
    'tiny positive divisor' = '1,0,1e-100'
    'tiny negative divisor' = '1,0,-1e-100'
    'quotient overflow' = '1e100,0,1e-300'
    'subtraction overflow' = '9e307,-9e307,2'
    'omitted x' = ',10,2'
    'omitted mean' = '12,,2'
    'omitted divisor' = '12,10,'
    'all omitted' = ',,'
    'x error before mean error' = 'E7,E8,2'
    'mean error before divisor error' = '12,E8,E10'
    'x error with negative divisor' = 'E7,10,-2'
    'mean error with zero divisor' = '12,E10,0'
    'invalid x text with zero divisor' = '"abc",10,0'
    'invalid mean text with divisor error' = '12,E4,E7'
}
foreach ($label in $standardize.Keys) {
    Add-Case "STANDARDIZE $label" "STANDARDIZE($($standardize[$label]))"
}
Add-Case 'STANDARDIZE no arguments' 'STANDARDIZE()' -AllowEntryRejection
foreach ($position in 0..2) {
    foreach ($label in $coercions.Keys) {
        $operands = @('12', '10', '2')
        $operands[$position] = $coercions[$label]
        $argumentName = @('x', 'mean', 'divisor')[$position]
        Add-Case "STANDARDIZE $argumentName $label" "STANDARDIZE($($operands -join ','))"
    }
}

Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelStatWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint processId);
}
'@

$previousPids = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$application = $books = $book = $sheets = $sheet = $null
$owned = $false
[uint32] $excelPid = 0
$inputReport = @()
try {
    $application = New-Object -ComObject Excel.Application
    [void] [ExcelStatWindow]::GetWindowThreadProcessId([IntPtr] $application.Hwnd, [ref] $excelPid)
    if ($excelPid -eq 0 -or $excelPid -in $previousPids) { throw 'COM did not give this capture a fresh Excel process.' }
    $owned = $true

    $application.Visible = $false
    $application.DisplayAlerts = $false
    $application.AutomationSecurity = 3
    $application.UseSystemSeparators = $false
    $application.DecimalSeparator = '.'
    $application.ThousandsSeparator = ','
    $books = $application.Workbooks
    if ($books.Count -ne 0) { throw 'The new instance already has open workbooks.' }

    $book = $books.Add(-4167) # xlWBATWorksheet
    $book.RemovePersonalInformation = $true
    $sheets = $book.Worksheets
    $sheet = $sheets.Item(1)
    $sheet.Name = 'Transforms'
    $application.Calculation = -4105 # xlCalculationAutomatic

    function Set-Cell([string] $Address, [string] $Property, $Value) {
        $cell = $sheet.Range($Address)
        try {
            switch ($Property) {
                'Formula' { $cell.Formula = [string] $Value }
                'NumberFormat' { $cell.NumberFormat = [string] $Value }
                'Value2' {
                    if ($Value -is [double]) { $cell.Value2 = [double] $Value }
                    elseif ($Value -is [bool]) { $cell.Value2 = [bool] $Value }
                    else { $cell.Value2 = [string] $Value }
                }
            }
        }
        finally { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($cell) }
    }

    Set-Cell A1 Value2 'Case'
    Set-Cell B1 Value2 'Native result'
    Set-Cell D1 Value2 'Input control'
    Set-Cell E1 Value2 'Input'
    foreach ($address in $inputs.Keys) {
        $control = $inputs[$address]
        Set-Cell ($address -replace '^E', 'D') Value2 $control.Name
        switch ($control.Kind) {
            'text' {
                Set-Cell $address NumberFormat '@'
                Set-Cell $address Value2 $control.Value
            }
            'formula' { Set-Cell $address Formula $control.Value }
            'value' { Set-Cell $address Value2 $control.Value }
        }

        $inputCell = $sheet.Range($address)
        try { $observed = $inputCell.Value2 }
        finally { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($inputCell) }
        $inputReport += [ordered]@{
            cell = $address
            name = $control.Name
            inputKind = $control.Kind
            submitted = if ($control.Kind -ne 'blank') { $control.Value }
            submittedBinary64 = if ($control.Kind -eq 'value' -and $control.Value -is [double]) { Get-Bits $control.Value }
            comBinary64 = if ($observed -is [double]) { Get-Bits $observed }
            saved = $null
        }
    }

    foreach ($case in $cases) {
        Set-Cell $case.labelCell Value2 $case.case
        try { Set-Cell $case.resultCell Formula $case.submitted }
        catch [Runtime.InteropServices.COMException] {
            if (-not $case.allowEntryRejection -or $_.Exception.HResult.ToString('X8', $invariant) -cne '800A03EC') {
                throw "Excel rejected $($case.submitted) at $($case.resultCell): $($_.Exception.Message)"
            }
            $case.entryError = $_.Exception.HResult.ToString('X8', $invariant)
            Set-Cell $case.resultCell Value2 'Formula entry rejected'
        }
        $case.Remove('allowEntryRejection')
    }
    $application.CalculateFullRebuild()
    if ($application.CalculationState -ne 0) { throw 'Excel calculation is still pending.' }
    foreach ($case in $cases) {
        if ($null -ne $case.entryError) { continue }
        $resultCell = $sheet.Range($case.resultCell)
        try {
            $case.comFormula = [string] $resultCell.Formula
            $observed = $resultCell.Value2
            if ($observed -is [double]) { $case.comBinary64 = Get-Bits $observed }
        }
        finally { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($resultCell) }
    }
    $producer = [ordered]@{
        application = 'Microsoft Excel for Windows'
        excelVersion = [string] $application.Version
        excelBuild = [string] $application.Build
        excelExeFileVersion = (Get-Item -LiteralPath (Join-Path $application.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        calculationVersion = [int] $application.CalculationVersion
        osVersion = [Environment]::OSVersion.Version.ToString()
        uiCulture = [Globalization.CultureInfo]::CurrentUICulture.Name
        culture = [Globalization.CultureInfo]::CurrentCulture.Name
        powerShellVersion = $PSVersionTable.PSVersion.ToString()
        generatedUtc = [DateTime]::UtcNow.ToString('o')
        formulaSyntax = 'Range.Formula (invariant); decimal dot and thousands comma'
        calculation = 'Automatic; CalculateFullRebuild; SaveAs format 51'
    }
    $book.SaveAs($workbookPath, 51)
}
finally {
    if ($owned) {
        try {
            if ($null -ne $book) { $book.Close($false) }
        }
        finally { $application.Quit() }
    }
    foreach ($com in @($sheet, $sheets, $book, $books, $application)) {
        if ($null -ne $com) { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($com) }
    }
    if ($owned) { Wait-Process -Id $excelPid -Timeout 15 -ErrorAction SilentlyContinue }
    if ($owned -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
        throw "Owned Excel process $excelPid did not exit after Quit."
    }
}

$saved = Read-Workbook $workbookPath
foreach ($case in $cases) { $case.cache = Confirm-Case $saved.Cells $case }
foreach ($inputCell in $inputReport) { $inputCell.saved = $saved.Cells[$inputCell.cell] }

foreach ($inputCell in $inputReport | Where-Object { $_.cell -in @('E11', 'E12', 'E13', 'E14') }) {
    if ($inputCell.submittedBinary64 -cne $inputCell.comBinary64 -or
        $inputCell.submittedBinary64 -cne $inputCell.saved.binary64) {
        throw "Excel changed the adjacent binary64 value at $($inputCell.cell)."
    }
}
foreach ($address in @('E7', 'E8', 'E9', 'E10')) {
    if ($saved.Cells[$address].xmlType -ne 'e' -or $saved.Cells[$address].value -cne $inputs[$address].Name) {
        throw "Input error cache differs at $address."
    }
}
foreach ($address in @('E3', 'E4')) {
    if ($saved.Cells[$address].xmlType -ne 's' -or $saved.Cells[$address].text -cne $inputs[$address].Value) {
        throw "Input string type or value differs at $address."
    }
}
if ($null -ne $saved.Cells['E2']) { throw 'The blank reference must remain physically absent.' }
if ($saved.Cells['E5'].xmlType -ne 'b' -or $saved.Cells['E5'].value -cne '1' -or
    $saved.Cells['E6'].xmlType -ne 'b' -or $saved.Cells['E6'].value -cne '0') {
    throw 'Boolean reference controls were not saved as Boolean cells.'
}
[ordered]@{
    producer = $producer
    workbook = 'stat-transforms.xlsx'
    worksheetPart = 'xl/worksheets/sheet1.xml'
    workbookSha256 = (Get-FileHash -LiteralPath $workbookPath).Hash.ToLowerInvariant()
    sheetSha256 = $saved.SheetSha256
    calculationXml = $saved.CalculationProperties
    inputs = $inputReport
    cases = $cases
} | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $reportPath -Encoding utf8NoBOM

& $PSCommandPath -VerifyWorkbook $workbookPath -Report $reportPath
