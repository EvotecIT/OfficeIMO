# Run in a fresh Windows PowerShell 7 process after checking benchmark reservations.
[CmdletBinding()]
param([Parameter(Mandatory)][string]$OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $output) {
    if (-not (Test-Path -LiteralPath $output -PathType Container) -or
        @(Get-ChildItem -LiteralPath $output -Force).Count) { throw 'Choose a new or empty output directory.' }
} else {
    New-Item -ItemType Directory -Path $output | Out-Null
}

Add-Type @'
using System.Runtime.InteropServices;
public static class ExcelArrayOracleWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint pid);
}
'@
Add-Type -AssemblyName System.IO.Compression.FileSystem

$inputs = [ordered]@{
    A1 = 2; A2 = 3; A3 = 4; B1 = 10; B2 = 20; B3 = 30
    D1 = 1; E1 = 2; F1 = 3; D2 = 4; E2 = 5; F2 = 6
    H1 = 10; I1 = 20; H2 = 30; I2 = 40; H3 = 50; I3 = 60
    J4 = '7'; J5 = 'bad'; J6 = $true; J7 = $false
    L4 = 1; M4 = 2; L5 = 4; M5 = 5; N5 = 6
    P4 = 10; Q4 = 20; P5 = 30; Q5 = 40; P6 = 50
}
$inputFormulas = [ordered]@{
    L1 = '=1/0'; L2 = '=NA()'; M1 = '=#REF!'; M2 = '=SQRT(-1)'
    N4 = '=1/0'; Q6 = '=#REF!'
}
$cases = [ordered]@{
    A1  = @('Size-controlled first spill', '=SEQUENCE(Source!J1)*10', 'B1')
    D1  = @('Dependent spill using A1# as an operand', '=A1#+100', 'E1')
    B8  = @('Range times range', '=Source!A1:A3*Source!B1:B3', 'A8')
    B12 = @('Scalar times range', '=2*Source!A1:A3', 'A12')
    B16 = @('Row vector plus column vector', '=Source!D1:F1+Source!A1:A3', 'A16')
    B21 = @('2x3 plus 3x2', '=Source!D1:F2+Source!H1:I3', 'A21')
    B26 = @('Paired errors, left source first', '=Source!L1:L2+Source!M1:M2', 'A26')
    B30 = @('Paired errors, right source first', '=Source!M1:M2+Source!L1:L2', 'A30')
    B34 = @('Blank, numeric text, text, TRUE and FALSE plus 1', '=Source!J3:J7+1', 'A34')
    B40 = @('Range division with zero denominator', '=Source!A1:A3/{1;0;2}', 'A40')
    B44 = @('Elementwise concatenation', '=Source!A1:A3&":"&Source!B1:B3', 'A44')
    B48 = @('Multiple operators with default precedence', '=Source!A1:A3+Source!B1:B3*2-1', 'A48')
    B52 = @('Multiple operators with parentheses', '=(Source!A1:A3+Source!B1:B3)*2-1', 'A52')
    B56 = @('Power and percent', '=Source!A1:A3^2*25%', 'A56')
    B60 = @('Errors opposite missing positions, 2x3 first', '=Source!L4:N5+Source!P4:Q6', 'A60')
    B65 = @('Errors opposite missing positions, 3x2 first', '=Source!P4:Q6+Source!L4:N5', 'A65')
    B70 = @('Blocked spill', '=SEQUENCE(1,3)', 'A70')
}

function Get-LiveCases($sheet) {
    foreach ($address in $cases.Keys) {
        $anchor = $sheet.Range($address)
        $range = $anchor
        if ($anchor.HasSpill) { $range = $anchor.SpillingToRange }
        $items = foreach ($cell in $range.Cells) {
            $cellAddress = $cell.Address($false, $false)
            $value = $cell.Value2
            if ($value -is [System.Runtime.InteropServices.ErrorWrapper]) { $value = $value.ErrorCode }
            $errorType = if ($value -is [int] -and $value -lt 0) { $sheet.Evaluate("ERROR.TYPE($cellAddress)") }
            if ($null -ne $errorType -and $errorType -lt 1) {
                throw "Excel could not report ERROR.TYPE at $cellAddress."
            }
            [ordered]@{ address = $cellAddress; text = $cell.Text; value2 = $value; errorType = $errorType }
        }
        [ordered]@{
            anchor = $address
            case = $cases[$address][0]
            assignedFormula2 = $cases[$address][1]
            readbackFormula2 = $anchor.Formula2
            spill = if ($anchor.HasSpill) { $range.Address($false, $false) }
            cells = @($items)
        }
    }
}

function Read-Part($zip, $path) {
    $reader = [IO.StreamReader]::new($zip.GetEntry($path).Open())
    try { $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-SheetXml($zip, $workbookXml, $relationships, $name) {
    $sheet = $workbookXml.workbook.sheets.sheet | Where-Object name -eq $name
    $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $relationship = $relationships.Relationships.Relationship | Where-Object Id -eq $id
    [xml](Read-Part $zip "xl/$($relationship.Target)")
}

function Get-SavedSnapshot($path, $size, $liveCases) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $workbookXml = [xml](Read-Part $zip 'xl/workbook.xml')
        $relationships = [xml](Read-Part $zip 'xl/_rels/workbook.xml.rels')
        $resultXml = Get-SheetXml $zip $workbookXml $relationships 'Results'
        $sourceXml = Get-SheetXml $zip $workbookXml $relationships 'Source'
        foreach ($case in $liveCases) {
            foreach ($cell in $case.cells) {
                $saved = $resultXml.SelectSingleNode("//*[local-name()='c' and @r='$($cell.address)']")
                if ($null -eq $saved -or $null -eq $saved.SelectSingleNode("./*[local-name()='v']")) {
                    throw "Missing original cache at $($cell.address)."
                }
                $cell['savedCellXml'] = $saved.OuterXml
            }
        }
        $sourceCells = [ordered]@{}
        foreach ($address in @('J1', 'J3') + @($inputs.Keys) + @($inputFormulas.Keys)) {
            $cell = $sourceXml.SelectSingleNode("//*[local-name()='c' and @r='$address']")
            $sourceCells[$address] = if ($null -ne $cell) { $cell.OuterXml }
        }
        $parts = [ordered]@{}
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -match '^xl/(sharedStrings\.xml$|metadata\.xml$|richData/.*\.xml$)') {
                $parts[$entry.FullName] = Read-Part $zip $entry.FullName
            }
        }
        [ordered]@{
            workbook = [IO.Path]::GetFileName($path)
            sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            size = $size
            cases = $liveCases
            sourceCellsXml = $sourceCells
            blockerCellXml = $resultXml.SelectSingleNode("//*[local-name()='c' and @r='C70']").OuterXml
            supportingParts = $parts
        }
    } finally { $zip.Dispose() }
}

# Check the actual Excel window PID before modifying any application state.
$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$book = $null
$owned = $false
$saves = @()
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelProcessId = 0
    [void][ExcelArrayOracleWindow]::GetWindowThreadProcessId([IntPtr]([long]$excel.Hwnd), [ref]$excelProcessId)
    if (-not $excelProcessId -or $existing -contains $excelProcessId -or $excel.Workbooks.Count -ne 0) {
        throw 'COM did not return a newly started, empty Excel process.'
    }
    $owned = $true
    Write-Host "Owned Excel PID $excelProcessId"
    $excel.DisplayAlerts = $false
    $appInfo = [ordered]@{
        version = $excel.Version
        build = $excel.Build
        executableVersion = (Get-Process -Id $excelProcessId).MainModule.FileVersionInfo.FileVersion
        operatingSystem = $excel.OperatingSystem
        uiLanguageLcid = $excel.LanguageSettings.LanguageID(2)
        decimalSeparator = $excel.DecimalSeparator
        listSeparator = $excel.International(5)
    }
    $book = $excel.Workbooks.Add(-4167) # xlWBATWorksheet
    $results = $book.Worksheets.Item(1)
    $results.Name = 'Results'
    $source = $book.Worksheets.Add([Type]::Missing, $results)
    $source.Name = 'Source'
    $source.Move([Type]::Missing, $results)
    $source.Range('J4').NumberFormat = '@'
    foreach ($address in $inputs.Keys) {
        $value = $inputs[$address]
        $cell = $source.Range($address)
        if ($value -is [int]) {
            $cell.Value2 = [double]$value
        } elseif ($value -is [bool]) {
            $cell.Value2 = [bool]$value
        } else {
            $cell.Value2 = [string]$value
        }
    }
    foreach ($address in $inputFormulas.Keys) { $source.Range($address).Formula2 = $inputFormulas[$address] }

    $results.Range('A:A').ColumnWidth = 52
    $results.Range('B:B').ColumnWidth = 32
    $results.Range('C:D').ColumnWidth = 14
    $results.Range('E:E').ColumnWidth = 50
    $results.Range('C70').Value2 = 'occupied'
    $source.Range('J1').Value2 = [double]3
    foreach ($address in $cases.Keys) {
        $results.Range($cases[$address][2]).Value2 = $cases[$address][0]
        $results.Range($address).Formula2 = $cases[$address][1]
    }
    $results.Activate()
    $book.RemovePersonalInformation = $true
    foreach ($size in 3, 5) {
        if ($size -eq 5) { $source.Range('J1').Value2 = [double]$size }
        $excel.CalculateFullRebuild()
        if ($excel.CalculationState -ne 0) { throw 'Excel did not report calculation complete.' }
        $liveCases = @(Get-LiveCases $results)
        if ($liveCases[0].spill -ne "A1:A$size" -or $liveCases[1].spill -ne "D1:D$size") {
            throw "Unexpected source/dependent spill geometry for size $size."
        }
        $path = Join-Path $output "ExcelArrayOracle-size$size.xlsx"
        $book.SaveAs($path, 51, [Type]::Missing, [Type]::Missing, $false, $false, 1, 2, $false, [Type]::Missing, [Type]::Missing, $true)
        $saves += [ordered]@{ path = $path; size = $size; liveCases = $liveCases }
    }
} finally {
    try { if ($null -ne $book) { $book.Close($false) } } finally {
        if ($owned) { $excel.Quit() }
    }
}

[ordered]@{
    capturedUtc = [DateTime]::UtcNow.ToString('o')
    excel = $appInfo
    procedure = 'Range.Formula2, Application.CalculateFullRebuild for each size, separate original Workbook.SaveAs (51), read-only ZIP cache extraction'
    snapshots = @(foreach ($save in $saves) { Get-SavedSnapshot $save.path $save.size $save.liveCases })
} | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $output 'ExcelArrayOracle.json') -Encoding UTF8
