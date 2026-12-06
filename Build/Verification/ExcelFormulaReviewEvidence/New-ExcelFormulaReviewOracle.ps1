#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Windows desktop Excel is required.' }
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) { throw 'Supply a new output directory.' }

Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class ExcelOracleWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint processId);
}
'@
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Release-Com($Object) {
    if ($null -ne $Object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object) }
}

function Set-Probe($Sheet, [string] $Cell, [string] $Label, [string] $Formula) {
    $record = [ordered]@{
        sheet = $Sheet.Name
        cell = $Cell
        case = $Label
        submittedFormula2 = $Formula
        accepted = $false
    }
    $range = $Sheet.Range($Cell)
    try {
        try {
            $range.Formula2 = $Formula
            $record.accepted = $true
        } catch {
            $record.hresult = '0x{0:X8}' -f $_.Exception.GetBaseException().HResult
            $record.error = $_.Exception.GetBaseException().Message
        }
    } finally { Release-Com $range }
    $probes.Add($record)
}

function Set-DefinedName($Book, [string] $Name, [string] $Formula) {
    # These definitions contain no separator characters inside strings or arrays.
    $localFormula = $Formula.Replace(',', $listSeparator)
    $record = [ordered]@{
        name = $Name
        invariantFormula = $Formula
        submittedRefersToLocal = $localFormula
        accepted = $false
    }
    $names = $Book.Names
    $defined = $null
    try {
        try {
            $missing = [Type]::Missing
            $defined = $names.Add($Name, $missing, $missing, $missing, $missing, $missing, $missing, $localFormula)
            $record.accepted = $true
            $record.excelRefersTo = $defined.RefersTo
            $record.excelRefersToLocal = $defined.RefersToLocal
        } catch {
            $record.hresult = '0x{0:X8}' -f $_.Exception.GetBaseException().HResult
            $record.error = $_.Exception.GetBaseException().Message
        }
    } finally {
        Release-Com $defined
        Release-Com $names
    }
    $nameAttempts.Add($record)
}

function Set-Input($Sheet, [string] $Cell, $Value) {
    $range = $Sheet.Range($Cell)
    try {
        if ($Value -is [string]) { $range.NumberFormat = '@' }
        if ($Value -is [bool]) {
            # Use explicit VT_BOOL because the PowerShell COM adapter coerces this setter.
            [void]$range.GetType().InvokeMember('Value2', 'SetProperty', $null, $range, [object[]]@([bool]$Value))
        } elseif ($Value -is [double]) {
            $range.Value2 = [double]$Value
        } else {
            $range.Value2 = [string]$Value
        }
    } finally { Release-Com $range }
}

function Get-ProbeState($Sheets, $Probe) {
    $sheet = $Sheets.Item($Probe.sheet)
    $range = $sheet.Range($Probe.cell)
    $spilling = $null
    try {
        $hasSpill = $range.HasSpill
        if ($hasSpill -and $range.HasFormula) { $spilling = $range.SpillingToRange }
        [ordered]@{
            hasFormula = [bool]$range.HasFormula
            formula2 = $(if ($range.HasFormula) { $range.Formula2 } else { $null })
            display = $range.Text
            hasSpill = [bool]$hasSpill
            spillAddress = $(if ($null -ne $spilling) { $spilling.Address() } else { $null })
            spillRows = $(if ($null -ne $spilling) {
                $rows = $spilling.Rows
                try { $rows.Count } finally { Release-Com $rows }
            } else { $null })
            spillColumns = $(if ($null -ne $spilling) {
                $columns = $spilling.Columns
                try { $columns.Count } finally { Release-Com $columns }
            } else { $null })
        }
    } finally {
        Release-Com $spilling
        Release-Com $range
        Release-Com $sheet
    }
}

function Set-LetCases($Sheets) {
    $aggregates = $Sheets.Item('LET Aggregates')
    $shapes = $Sheets.Item('LET Shape')
    $comparisons = $Sheets.Item('LET Comparisons')
    try {
        Set-Input $aggregates 'J1' '8'
        Set-Input $aggregates 'J2' $true
        Set-Input $aggregates 'J3' 2.0
        Set-Input $aggregates 'J4' 4.0
        $expressions = [ordered]@{
            'scalar numeric text' = '"8"'
            'scalar Boolean' = 'TRUE'
            'one-cell numeric text array' = '{"8"}'
            'one-cell Boolean array' = '{TRUE}'
            'one-cell numeric array' = '{2}'
            'double-brace numeric text syntax' = '{{"8"}}'
            'double-brace Boolean syntax' = '{{TRUE}}'
            'double-brace numeric syntax' = '{{2}}'
            'mixed multi-cell array' = '{2,"8",TRUE;4,"10",FALSE}'
            'one-cell text reference' = 'J1'
            'one-cell Boolean reference' = 'J2'
            'one-cell numeric reference' = 'J3'
            'mixed multi-cell reference' = 'J1:J4'
        }
        $row = 1
        foreach ($entry in $expressions.GetEnumerator()) {
            Set-Probe $aggregates "A$row" "$($entry.Key) / standalone LET" ('=LET(bound,{0},bound)' -f $entry.Value)
            $column = [int][char]'E'
            foreach ($aggregate in 'SUM', 'AVERAGE', 'COUNT') {
                $cases = [ordered]@{
                    'aggregate of LET' = '={0}(LET(bound,{1},bound))'
                    'direct argument' = '={0}({1})'
                    'aggregate inside LET' = '=LET(bound,{1},{0}(bound))'
                }
                $caseRow = $row
                foreach ($case in $cases.GetEnumerator()) {
                    Set-Probe $aggregates "$([char]$column)$caseRow" "$($entry.Key) / $aggregate / $($case.Key)" ($case.Value -f $aggregate, $entry.Value)
                    $caseRow++
                }
                $column++
            }
            $row += 3
        }

        Set-Input $shapes 'J1' 9.0
        Set-Probe $shapes 'K1' 'error reference source' '=NA()'
        $shapeExpressions = [ordered]@{
            'number' = '9'
            'numeric text' = '"8"'
            'Boolean' = 'TRUE'
            'computed two by three array' = 'SEQUENCE(2,3)'
            'computed one-cell array' = 'SEQUENCE(1,1)'
            'scalar error' = 'NA()'
            'computed array containing errors' = 'IF(SEQUENCE(2,3)=2,NA(),SEQUENCE(2,3))'
            'single-cell reference' = 'J1'
            'range containing blank cells and an error' = 'J1:K3'
            'single-cell error reference' = 'K1'
            'invalid reference' = '#REF!'
        }
        $row = 1
        foreach ($entry in $shapeExpressions.GetEnumerator()) {
            $column = [int][char]'B'
            foreach ($dimension in 'ROWS', 'COLUMNS') {
                Set-Probe $shapes "$([char]$column)$row" "$($entry.Key) / $dimension / of LET" ('={0}(LET(bound,{1},bound))' -f $dimension, $entry.Value)
                $column++
                Set-Probe $shapes "$([char]$column)$row" "$($entry.Key) / $dimension / inside LET" ('=LET(bound,{1},{0}(bound))' -f $dimension, $entry.Value)
                $column++
                Set-Probe $shapes "$([char]$column)$row" "$($entry.Key) / $dimension / direct" ('={0}({1})' -f $dimension, $entry.Value)
                $column++
            }
            $row++
        }

        $comparisonExpressions = [ordered]@{
            'blank A1 comparison' = 'A1=""'
            'scalar comparison' = '1=1'
            'row vector comparison' = '{1,2}=1'
            'numeric one-cell array comparison' = '{1}=1'
            'Boolean one-cell array comparison' = '{TRUE}=TRUE'
            'numeric one-cell array alone' = '{1}'
            'Boolean one-cell array alone' = '{TRUE}'
        }
        $row = 1
        foreach ($entry in $comparisonExpressions.GetEnumerator()) {
            Set-Probe $comparisons "B$row" "$($entry.Key) / LET" ('=LET(bound,{0},bound)' -f $entry.Value)
            Set-Probe $comparisons "E$row" "$($entry.Key) / direct" ('={0}' -f $entry.Value)
            Set-Probe $comparisons "H$row" "$($entry.Key) / ROWS of binding" ('=LET(bound,{0},ROWS(bound))' -f $entry.Value)
            Set-Probe $comparisons "I$row" "$($entry.Key) / COLUMNS of binding" ('=LET(bound,{0},COLUMNS(bound))' -f $entry.Value)
            $row++
        }
    } finally {
        Release-Com $comparisons
        Release-Com $shapes
        Release-Com $aggregates
    }
}

function Set-LambdaCases($Book, $Sheets) {
    $aggregates = $Sheets.Item('LAMBDA Aggregates')
    $closures = $Sheets.Item('LAMBDA Closures')
    $callable = $Sheets.Item('Callable Alone')
    try {
        $bodies = [ordered]@{
            ReturnSequence = 'SEQUENCE(item,2)'
            ReturnText = '"8"'
            ReturnTextArray = '{"8"}'
            ReturnBoolArray = '{TRUE}'
            ReturnNumberArray = '{2}'
        }
        $row = 1
        foreach ($entry in $bodies.GetEnumerator()) {
            $lambda = 'LAMBDA(item,{0})' -f $entry.Value
            Set-DefinedName $Book $entry.Key "=$lambda"
            Set-Probe $aggregates "A$row" "$($entry.Key) / inline raw return" "=$lambda(2)"
            Set-Probe $aggregates "D$row" "$($entry.Key) / named raw return" "=$($entry.Key)(2)"
            $column = [int][char]'G'
            foreach ($aggregate in 'SUM', 'AVERAGE', 'COUNT') {
                Set-Probe $aggregates "$([char]$column)$row" "$($entry.Key) / $aggregate / inline" "=$aggregate($lambda(2))"
                Set-Probe $aggregates "$([char]$column)$($row + 1)" "$($entry.Key) / $aggregate / named" "=$aggregate($($entry.Key)(2))"
                $column++
            }
            $row += 3
        }

        $factory = 'LAMBDA(offsetValue,LET(saved,offsetValue,LAMBDA(item,item+saved)))'
        Set-DefinedName $Book 'MakeNamedAdder' "=$factory"
        Set-DefinedName $Book 'NamedAddFive' '=LET(addFive,MakeNamedAdder(5),addFive)'
        Set-Probe $closures 'A1' 'inline factory and returned callable through LET' "=LET(makeAdder,$factory,addFive,makeAdder(5),addFive(2))"
        Set-Probe $closures 'A2' 'named factory and returned callable through LET' '=LET(addFive,MakeNamedAdder(5),addFive(2))'
        Set-Probe $closures 'A3' 'defined name storing returned callable' '=NamedAddFive(2)'
        Set-Probe $closures 'A4' 'two independent captures through one inline factory' "=LET(makeAdder,$factory,addFive,makeAdder(5),addTen,makeAdder(10),addFive(2)+addTen(3))"
        Set-Probe $callable 'A1' 'inline returned callable stored alone in a cell' "=LET(makeAdder,$factory,makeAdder(5))"
        Set-Probe $callable 'A2' 'named returned callable stored alone in a cell' '=LET(addFive,MakeNamedAdder(5),addFive)'
        Set-Probe $callable 'A3' 'defined name returning callable stored alone in a cell' '=NamedAddFive'
    } finally {
        Release-Com $callable
        Release-Com $closures
        Release-Com $aggregates
    }
}

function Set-SpillCases($Sheets) {
    $dependents = $Sheets.Item('Dependents')
    $source = $Sheets.Item('Source')
    try {
        Set-Probe $source 'A1' 'earlier spill reading later spill child B2' '=SEQUENCE(2,1,B2+10)'
        Set-Probe $source 'B1' 'later spill reading untouched D1' '=SEQUENCE(2,1,D1+1)'
        Set-Probe $dependents 'A1' 'cross-sheet spill consumer on first sheet' '=SUM(Source!B1#)'
        $blank = $source.Range('D1')
        try {
            if ($blank.HasFormula -or $null -ne $blank.Value2) { throw 'Source!D1 is not blank.' }
        } finally { Release-Com $blank }
    } finally {
        Release-Com $source
        Release-Com $dependents
    }
}

function Set-ThreeDimensionalCases($Sheets) {
    for ($index = 1; $index -le 3; $index++) {
        $sheet = $Sheets.Item("Sheet$index")
        try {
            Set-Input $sheet 'A1' ([double]$index)
            Set-Input $sheet 'B2' ([double](10 * $index))
            Set-Input $sheet 'C3' ([double](100 * $index))
            Set-Input $sheet 'D4' ([double](1000 * $index))
        } finally { Release-Com $sheet }
    }
    $summary = $Sheets.Item('Summary')
    try {
        Set-Probe $summary 'A1' 'repeated quoted 3D qualifier' "=SUM('Sheet1:Sheet3'!A1:'Sheet1:Sheet3'!C3)"
        Set-Probe $summary 'A2' 'single quoted 3D qualifier' "=SUM('Sheet1:Sheet3'!A1:C3)"
        Set-Probe $summary 'A3' 'single unquoted 3D qualifier' '=SUM(Sheet1:Sheet3!A1:C3)'
        Set-Probe $summary 'A4' 'explicit reference to deleted endpoint control' '=SUM(Sheet1!A1:C3,Sheet3!A1:C3)'
    } finally { Release-Com $summary }
}

function New-Oracle([string] $File, [string[]] $SheetNames, [scriptblock] $Populate, [string] $DeleteEndpoint) {
    $probes = [Collections.Generic.List[object]]::new()
    $nameAttempts = [Collections.Generic.List[object]]::new()
    $book = $workbooks.Add(-4167) # xlWBATWorksheet
    $sheets = $book.Worksheets
    try {
        $first = $sheets.Item(1)
        try { $first.Name = $SheetNames[0] } finally { Release-Com $first }
        foreach ($name in ($SheetNames | Select-Object -Skip 1)) {
            $last = $sheets.Item($sheets.Count)
            $next = $null
            try {
                $next = $sheets.Add([Type]::Missing, $last)
                $next.Name = $name
            } finally {
                Release-Com $next
                Release-Com $last
            }
        }

        # Suppress workbook author metadata at the source, without rewriting the XLSX.
        $book.RemovePersonalInformation = $true
        $application.Calculation = -4135 # xlCalculationManual
        & $Populate $book $sheets
        $application.CalculateFullRebuild()
        if ($DeleteEndpoint) {
            foreach ($probe in $probes) { $probe.beforeDeletion = Get-ProbeState $sheets $probe }
            $endpoint = $sheets.Item($DeleteEndpoint)
            try { [void]$endpoint.Delete() } finally { Release-Com $endpoint }
        }

        # Saved workbooks use the default automatic calculation mode.
        $application.Calculation = -4105 # xlCalculationAutomatic
        $application.CalculateFullRebuild()
        if ($application.CalculationState -ne 0) { throw 'Excel did not finish CalculateFullRebuild.' }
        foreach ($probe in $probes) { $probe.afterFullRebuild = Get-ProbeState $sheets $probe }
        $book.SaveAs((Join-Path $destination $File), 51) # xlOpenXMLWorkbook
        [ordered]@{
            file = $File
            deletedEndpoint = $DeleteEndpoint
            formulaAttempts = $probes.ToArray()
            nameAttempts = $nameAttempts.ToArray()
        }
    } finally {
        try { $book.Close($false) } finally {
            Release-Com $sheets
            Release-Com $book
        }
    }
}

function Read-ZipXml($Archive, [string] $Part) {
    $entry = $Archive.GetEntry($Part)
    if ($null -eq $entry) { return }
    $stream = $entry.Open()
    try {
        $document = [xml]::new()
        $document.XmlResolver = $null
        $document.Load($stream)
        return ,$document
    } finally { $stream.Dispose() }
}

function Get-Attributes($Element) {
    if ($null -eq $Element) { return $null }
    $attributes = [ordered]@{}
    foreach ($attribute in $Element.Attributes) { $attributes[$attribute.Name] = $attribute.Value }
    $attributes
}

function Read-SavedOracle([string] $File) {
    $path = Join-Path $destination $File
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $bookXml = Read-ZipXml $zip 'xl/workbook.xml'
        $relationships = Read-ZipXml $zip 'xl/_rels/workbook.xml.rels'
        $ns = [Xml.XmlNamespaceManager]::new($bookXml.NameTable)
        $ns.AddNamespace('s', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $targets = @{}
        foreach ($relationship in $relationships.DocumentElement.ChildNodes) {
            $target = [Uri]::new([Uri]'https://xlsx.invalid/xl/workbook.xml', $relationship.GetAttribute('Target'))
            $targets[$relationship.GetAttribute('Id')] = $target.AbsolutePath.TrimStart('/')
        }
        $sharedXml = Read-ZipXml $zip 'xl/sharedStrings.xml'
        $shared = if ($null -ne $sharedXml) {
            @($sharedXml.DocumentElement.ChildNodes | ForEach-Object { $_.InnerText })
        }
        $sheets = foreach ($sheet in $bookXml.SelectNodes('/s:workbook/s:sheets/s:sheet', $ns)) {
            $part = $targets[$sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')]
            $sheetXml = Read-ZipXml $zip $part
            $cells = foreach ($cell in $sheetXml.SelectNodes('//s:sheetData/s:row/s:c', $ns)) {
                $formula = $cell.SelectSingleNode('s:f', $ns)
                $value = $cell.SelectSingleNode('s:v', $ns)
                $type = $cell.GetAttribute('t')
                [ordered]@{
                    cell = $cell.GetAttribute('r')
                    type = $type
                    attributes = Get-Attributes $cell
                    formula = $(if ($null -ne $formula) { $formula.InnerText } else { $null })
                    formulaAttributes = Get-Attributes $formula
                    v = $(if ($null -ne $value) { $value.InnerText } else { $null })
                    sharedString = $(if ($type -eq 's') { @($shared)[[int]$value.InnerText] } else { $null })
                }
            }
            [ordered]@{
                name = $sheet.GetAttribute('name')
                part = $part
                dimension = $sheetXml.SelectSingleNode('/s:worksheet/s:dimension', $ns).GetAttribute('ref')
                sheetFormat = Get-Attributes ($sheetXml.SelectSingleNode('/s:worksheet/s:sheetFormatPr', $ns))
                cells = @($cells)
            }
        }
        $metadata = Read-ZipXml $zip 'xl/metadata.xml'
        [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            calculationProperties = Get-Attributes ($bookXml.SelectSingleNode('/s:workbook/s:calcPr', $ns))
            dynamicArrayMetadataXml = $(if ($null -ne $metadata) { $metadata.DocumentElement.OuterXml } else { $null })
            definedNames = @($bookXml.SelectNodes('/s:workbook/s:definedNames/s:definedName', $ns) | ForEach-Object {
                [ordered]@{ attributes = Get-Attributes $_; formula = $_.InnerText }
            })
            sheets = @($sheets)
        }
    } finally { $zip.Dispose() }
}

$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$application = $null
$workbooks = $null
$owned = $false
$process = $null
try {
    $application = New-Object -ComObject Excel.Application
    [uint32]$excelProcessId = 0
    [void][ExcelOracleWindow]::GetWindowThreadProcessId([IntPtr]$application.Hwnd, [ref]$excelProcessId)
    if (-not $excelProcessId -or $excelProcessId -in $existingExcelIds) { throw 'Excel activation did not yield an isolated process.' }
    $process = Get-Process -Id $excelProcessId
    $owned = $true
    Write-Host "Owned Excel PID $excelProcessId"
    $exe = Get-Item -LiteralPath $process.Path
    $signature = Get-AuthenticodeSignature -FilePath $exe.FullName
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch 'CN=Microsoft Corporation') {
        throw "Excel executable signature is not a valid Microsoft signature ($($signature.Status))."
    }
    $office = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    $listSeparator = [string]$application.International(5) # xlListSeparator
    $producer = [ordered]@{
        capturedUtc = [DateTime]::UtcNow.ToString('o')
        product = $exe.VersionInfo.ProductName
        productVersion = $exe.VersionInfo.ProductVersion
        fileVersion = $exe.VersionInfo.FileVersion
        excelVersion = $application.Version
        excelBuild = $application.Build
        calculationVersion = $application.CalculationVersion
        executableSha256 = (Get-FileHash -LiteralPath $exe.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
        signatureStatus = $signature.Status.ToString()
        signatureType = $signature.SignatureType.ToString()
        signer = $signature.SignerCertificate.Subject
        signerThumbprint = $signature.SignerCertificate.Thumbprint
        officeVersionToReport = $office.VersionToReport
        officeProductReleaseIds = $office.ProductReleaseIds
        officePlatform = $office.Platform
        listSeparator = $listSeparator
        invocation = 'Excel Range.Formula2, Names.Add(RefersToLocal), Application.CalculateFullRebuild, Workbook.SaveAs(51)'
    }
    $application.Visible = $false
    $application.DisplayAlerts = $false
    $application.AutomationSecurity = 3
    $application.EnableEvents = $false
    $workbooks = $application.Workbooks
    if ($workbooks.Count -ne 0) { throw 'Isolated Excel startup opened existing workbooks.' }

    [void](New-Item -ItemType Directory -Path $destination)
    $results = @(
        New-Oracle 'let.xlsx' @('LET Aggregates', 'LET Shape', 'LET Comparisons') { param($book, $sheets) Set-LetCases $sheets }
        New-Oracle 'lambda.xlsx' @('LAMBDA Aggregates', 'LAMBDA Closures', 'Callable Alone') { param($book, $sheets) Set-LambdaCases $book $sheets }
        New-Oracle 'spill-order.xlsx' @('Dependents', 'Source') { param($book, $sheets) Set-SpillCases $sheets }
        $threeDimensionalSheets = @('Summary', 'Sheet1', 'Sheet2', 'Sheet3')
        $populate3D = { param($book, $sheets) Set-ThreeDimensionalCases $sheets }
        New-Oracle '3d-original.xlsx' $threeDimensionalSheets $populate3D
        New-Oracle '3d-delete-first.xlsx' $threeDimensionalSheets $populate3D 'Sheet1'
        New-Oracle '3d-delete-last.xlsx' $threeDimensionalSheets $populate3D 'Sheet3'
    )
} finally {
    try {
        if ($owned) { $application.Quit() }
    } finally {
        Release-Com $workbooks
        Release-Com $application
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if ($owned -and -not $process.WaitForExit(10000)) { throw "Owned Excel PID $excelProcessId did not quit." }
    }
}

foreach ($result in $results) { $result.savedXlsx = Read-SavedOracle $result.file }
$report = [ordered]@{ producer = $producer; workbooks = $results } | ConvertTo-Json -Depth 20
[IO.File]::WriteAllText((Join-Path $destination 'observations.json'), $report, [Text.UTF8Encoding]::new($false))
