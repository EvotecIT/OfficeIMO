<#
.SYNOPSIS
Creates and verifies native formula caches with Windows desktop Excel.
.DESCRIPTION
Use the untouched Sources/OfficeIMO.TestAssets/Documents/ExcelFormulaCorpus/array-index-coercion.xlsx
from commit ea7dc373e0afd7096786edf6a86e1a88821fd9c5 as OriginalFixture.
Run in Windows PowerShell with Excel closed and supply a new disposable output directory.
.EXAMPLE
powershell -NoProfile -File Build/Verification/New-ExcelFormulaOracles.ps1 -OriginalFixture ./original/array-index-coercion.xlsx -OutputDirectory ./excel-oracles
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OriginalFixture,
    [Parameter(Mandatory)][string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Assert-Equal($Actual, $Expected, [string] $Context) {
    if ($Actual -cne $Expected) {
        throw "$Context expected '$Expected', got '$Actual'."
    }
}

function Read-Part($Zip, [string] $Name) {
    $reader = [IO.StreamReader]::new($Zip.GetEntry($Name).Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Workbook([string] $Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $sheets = [ordered]@{}
        foreach ($sheet in $workbook.workbook.sheets.sheet) {
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $rel = $rels.Relationships.Relationship | Where-Object Id -CEQ $id
            $part = Read-Part $zip ("xl/" + $rel.Target)
            $cells = [ordered]@{}
            foreach ($cell in $part.worksheet.sheetData.row.c) {
                $ns = $cell.NamespaceURI
                $formula = $cell.GetElementsByTagName('f', $ns).Item(0)
                $value = $cell.GetElementsByTagName('v', $ns).Item(0)
                $xmlType = if ($cell.HasAttribute('t')) { $cell.GetAttribute('t') }
                $cells[$cell.GetAttribute('r')] = [ordered]@{
                    formula = $(if ($formula) { $formula.InnerText })
                    formulaType = $(if ($formula) { $formula.GetAttribute('t') })
                    formulaRef = $(if ($formula) { $formula.GetAttribute('ref') })
                    xmlType = $xmlType
                    cacheType = $(if ($value) { if ($null -eq $xmlType) { 'n' } else { $xmlType } })
                    value = $(if ($value) { $value.InnerText })
                }
            }
            $sheets[$sheet.GetAttribute('name')] = $cells
        }
        $names = [ordered]@{}
        foreach ($name in $workbook.GetElementsByTagName('definedName', $workbook.DocumentElement.NamespaceURI)) {
            $names[$name.GetAttribute('name')] = $name.InnerText
        }
        [ordered]@{
            file = [IO.Path]::GetFileName($Path)
            sha256 = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
            definedNames = $names
            sheets = $sheets
        }
    } finally { $zip.Dispose() }
}

function Assert-Cache($Cells, [string] $Address, [string] $Formula, [string] $Type, [string] $Value) {
    if (-not $Cells.Contains($Address)) { throw "Missing stored cell $Address." }
    $cell = $Cells[$Address]
    $expectedFormula = if ($Formula.Length -gt 0) { $Formula }
    Assert-Equal $cell.formula $expectedFormula "$Address formula"
    Assert-Equal $cell.cacheType $Type "$Address cache type"
    Assert-Equal $cell.value $Value "$Address cached value"
}

function Save-Oracle($Book, [string] $Name) {
    $excel.CalculateFullRebuild()
    Assert-Equal $excel.CalculationState 0 'Excel calculation state'
    $Book.SaveAs((Join-Path $output "$Name.xlsx"), 51)
}

$original = (Resolve-Path -LiteralPath $OriginalFixture).Path
$before = Read-Workbook $original
Assert-Equal $before.sha256 '366f026e67be44319a244f4ea030318c7040b359599909291a9965539a1f7a2e' 'Original fixture SHA-256'
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw 'Specify a new output directory.' }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'An Excel process is already running. Use an idle Excel session.' }
[void] [IO.Directory]::CreateDirectory($output)

$comparisons = '1=1', '2>1', 'HSTACK(1)=1', 'HSTACK(2)>1'
$scales = '170', '161', '160', '159', '153'
$functions = 'STDEV', 'STDEVP', 'VAR', 'VARP'
$excel = New-Object -ComObject Excel.Application
$owned = $false
try {
    if ($excel.Workbooks.Count -ne 0 -or $excel.UserControl) { throw 'Excel instance is already in use.' }
    $owned = $true
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $version = [ordered]@{
        producer = 'Microsoft Excel for Windows desktop'
        version = [string] $excel.Version
        build = [string] $excel.Build
        fileVersion = (Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        generatedUtc = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
    }

    $book = $excel.Workbooks.Open($original, 0, $true)
    try {
        $book.Names.Item('NumericIndices').RefersTo = '={2,1}'
        Assert-Equal $book.Names.Item('NumericIndices').RefersTo '={2,1}' 'Invariant COM defined name'
        Save-Oracle $book 'array-index-coercion'
    } finally { $book.Close($false) }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Comparison Indices'
        for ($i = 0; $i -lt 9; $i++) {
            $sheet.Cells.Item(1 + [Math]::Floor($i / 3), 1 + ($i % 3)).Value2 = [double] ($i + 1)
        }
        for ($i = 0; $i -lt $comparisons.Length; $i++) {
            $row = 1 + (4 * $i)
            $test = $comparisons[$i]
            $sheet.Range("E$row").Formula2 = "=CHOOSECOLS(A1:C3,$test)"
            $sheet.Range("G$row").Formula2 = "=CHOOSEROWS(A1:C3,$test)"
        }

        $sheet = $book.Worksheets.Add([Type]::Missing, $sheet)
        $sheet.Name = 'Statistical Underflow'
        $row = 1
        foreach ($scale in $scales) {
            foreach ($function in $functions) {
                $arguments = "1E-$scale,2E-$scale"
                $sheet.Range("A$row").Formula2 = "=$function($arguments)"
                $sheet.Range("B$row").Formula2 = "=$function({$arguments})"
                $row++
            }
        }
        Save-Oracle $book 'comparison-indices-and-underflow'
    } finally { $book.Close($false) }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $dependents = $book.Worksheets.Item(1)
        $dependents.Name = 'Spill Dependents'
        $source = $book.Worksheets.Add([Type]::Missing, $dependents)
        $source.Name = 'Spill Source'
        $source.Range('A1').Formula2 = '=SEQUENCE(2,1,D1+1)'
        $dependents.Range('A1').Formula2 = "=SUM('Spill Source'!A1#)"
        $dependents.Range('A2').Formula2 = "=ROWS(INDEX('Spill Source'!A1#,0,1))"
        Save-Oracle $book 'cross-sheet-spill-dependents'
    } finally { $book.Close($false) }
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}

$repair = Read-Workbook (Join-Path $output 'array-index-coercion.xlsx')
$probes = Read-Workbook (Join-Path $output 'comparison-indices-and-underflow.xlsx')
$spill = Read-Workbook (Join-Path $output 'cross-sheet-spill-dependents.xlsx')

Assert-Equal ($repair.sheets.Keys -join '|') 'Index Coercion' 'Repaired sheet order'
Assert-Equal ($repair.definedNames.Keys -join '|') ($before.definedNames.Keys -join '|') 'Repaired defined-name inventory'
Assert-Equal $repair.definedNames.NumericIndices '{2,1}' 'Saved NumericIndices'
Assert-Equal $repair.definedNames.TextIndex $before.definedNames.TextIndex 'Saved TextIndex'
Assert-Equal $repair.definedNames.TextIndices $before.definedNames.TextIndices 'Saved TextIndices'
$originalCells = $before.sheets['Index Coercion']
$repairedCells = $repair.sheets['Index Coercion']
Assert-Equal ($repairedCells.Keys -join '|') ($originalCells.Keys -join '|') 'Repaired cell inventory'
foreach ($address in $originalCells.Keys) {
    foreach ($field in $originalCells[$address].Keys) {
        $expected = $originalCells[$address][$field]
        if ($address -eq 'E7' -and $field -eq 'value') { $expected = '27' }
        Assert-Equal $repairedCells[$address][$field] $expected "Index Coercion!$address $field"
    }
}

Assert-Equal ($probes.sheets.Keys -join '|') 'Comparison Indices|Statistical Underflow' 'Probe sheet order'
$cells = $probes.sheets['Comparison Indices']
for ($i = 0; $i -lt $comparisons.Length; $i++) {
    $row = 1 + (4 * $i)
    $test = $comparisons[$i].Replace('HSTACK(', '_xlfn.HSTACK(')
    $columnFormula = "_xlfn.CHOOSECOLS(A1:C3,$test)"
    $rowFormula = "_xlfn.CHOOSEROWS(A1:C3,$test)"
    if ($i -lt 2) {
        Assert-Cache $cells "E$row" $columnFormula 'n' '1'
        Assert-Cache $cells "E$($row + 1)" '' 'n' '4'
        Assert-Cache $cells "E$($row + 2)" '' 'n' '7'
        Assert-Cache $cells "G$row" $rowFormula 'n' '1'
        Assert-Cache $cells "H$row" '' 'n' '2'
        Assert-Cache $cells "I$row" '' 'n' '3'
        Assert-Equal $cells["E$row"].formulaRef "E${row}:E$($row + 2)" 'Column spill range'
        Assert-Equal $cells["G$row"].formulaRef "G${row}:I$row" 'Row spill range'
    } else {
        Assert-Cache $cells "E$row" $columnFormula 'e' '#VALUE!'
        Assert-Cache $cells "G$row" $rowFormula 'e' '#VALUE!'
    }
}

$cells = $probes.sheets['Statistical Underflow']
$positiveControl = @{
    STDEV = '7.0710678118654754E-154'
    STDEVP = '5.0000000000000002E-154'
    VAR = '5.0000000000000009E-307'
    VARP = '2.5000000000000005E-307'
}
$row = 1
foreach ($scale in $scales) {
    foreach ($function in $functions) {
        $arguments = "1E-$scale,2E-$scale"
        $expected = '0'
        if ($scale -eq '153') { $expected = $positiveControl[$function] }
        Assert-Cache $cells "A$row" "$function($arguments)" 'n' $expected
        Assert-Cache $cells "B$row" "$function({$arguments})" 'n' $expected
        $row++
    }
}

Assert-Equal ($spill.sheets.Keys -join '|') 'Spill Dependents|Spill Source' 'Spill sheet order'
$cells = $spill.sheets['Spill Dependents']
Assert-Cache $cells 'A1' "SUM(_xlfn.ANCHORARRAY('Spill Source'!A1))" 'n' '3'
Assert-Cache $cells 'A2' "ROWS(INDEX(_xlfn.ANCHORARRAY('Spill Source'!A1),0,1))" 'n' '2'
$cells = $spill.sheets['Spill Source']
Assert-Cache $cells 'A1' '_xlfn.SEQUENCE(2,1,D1+1)' 'n' '1'
Assert-Cache $cells 'A2' '' 'n' '2'
Assert-Equal $cells['A1'].formulaType 'array' 'Source spill formula type'
Assert-Equal $cells['A1'].formulaRef 'A1:A2' 'Source spill range'
if ($cells.Contains('D1')) { throw 'Expected Spill Source!D1 to be blank and unrecorded in the worksheet.' }

$procedure = 'Set formulas through Excel COM Formula2 and defined names through invariant RefersTo. Run CalculateFullRebuild, save as XLSX, close, then read the native XML caches and hash the ZIP.'
$script = 'Build/Verification/New-ExcelFormulaOracles.ps1'
function Write-Provenance($Workbook, $Evidence) {
    $record = $version + [ordered]@{ regeneration = $script; procedure = $procedure } + $Workbook + $Evidence
    $path = Join-Path $output ($Workbook.file -replace '\.xlsx$', '.provenance.json')
    [IO.File]::WriteAllText($path, (($record | ConvertTo-Json -Depth 10) + [Environment]::NewLine))
}
Write-Provenance $repair ([ordered]@{
    cases = 16
    originalNumericIndices = $before.definedNames.NumericIndices
    originalSha256 = $before.sha256
    sourceCommit = 'ea7dc373e0afd7096786edf6a86e1a88821fd9c5'
})
Write-Provenance $probes ([ordered]@{})
Write-Provenance $spill ([ordered]@{})
