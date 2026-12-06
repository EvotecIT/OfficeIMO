# Run in a fresh Windows PowerShell or pwsh process with native desktop Excel.
[CmdletBinding()]
param([Parameter(Mandatory)][string]$OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw 'Choose a new output directory.' }
New-Item -ItemType Directory -Path $output | Out-Null
$xlsx = Join-Path $output 'ExcelLambdaOracle.xlsx'
$seedPath = Join-Path $output 'name-seed.xlsx'
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Snapshot all existing Excel PIDs before COM activation. Do not touch the app
# if COM returned an instance in any of those processes.
Add-Type @'
using System.Runtime.InteropServices;
public static class ExcelOracleWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint pid);
}
'@
$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$book = $null
$owned = $false
$native = @()
$cases = [ordered]@{
    B2  = @('LET immediate call and spill consumption', '=LET(items,LAMBDA(size,SEQUENCE(size))(3),SUM(items))')
    B3  = @('LET returned closure', '=LET(makeAdder,LAMBDA(offsetValue,LAMBDA(item,item+offsetValue)),addFive,makeAdder(5),addFive(2))')
    B4  = @('Qualified local name with caller LET shadow', "=LET(fn,LAMBDA(item,item+1),'Rates (FY26)'!fn(2))")
    B5  = @('Qualified local name direct', "='Rates (FY26)'!fn(2)")
    B6  = @('Caller LET function control', '=LET(fn,LAMBDA(item,item+1),fn(2))')
    B7  = @('Named LAMBDA free workbook constant with caller LET shadow', '=LET(seedValue,1000,addSeed(2))')
    B8  = @('Named LAMBDA direct', '=addSeed(2)')
    B9  = @('Caller LET constant control', '=LET(seedValue,1000,seedValue+2)')
    B10 = @('REDUCE omitted initial value', '=REDUCE(,{2,3,4},LAMBDA(acc,item,acc*item))')
    B11 = @('SCAN omitted initial value', '=SCAN(,{2,3,4},LAMBDA(acc,item,acc*item))')
    B12 = @('MAKEARRAY integer dimensions control', '=MAKEARRAY(2,2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B14 = @('MAKEARRAY zero rows', '=MAKEARRAY(0,2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B15 = @('MAKEARRAY negative columns', '=MAKEARRAY(2,-1,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B16 = @('MAKEARRAY nonnumeric text rows', '=MAKEARRAY("bad",2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B17 = @('MAKEARRAY nonnumeric text columns', '=MAKEARRAY(2,"bad",LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B18 = @('MAKEARRAY numeric text rows', '=MAKEARRAY("2",1,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B20 = @('MAKEARRAY numeric text columns', '=MAKEARRAY(1,"2",LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B21 = @('MAKEARRAY TRUE rows', '=MAKEARRAY(TRUE,2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B22 = @('MAKEARRAY TRUE columns', '=MAKEARRAY(2,TRUE,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B24 = @('MAKEARRAY FALSE rows', '=MAKEARRAY(FALSE,2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B25 = @('MAKEARRAY FALSE columns', '=MAKEARRAY(2,FALSE,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B26 = @('MAKEARRAY fractional rows', '=MAKEARRAY(2.9,1,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B29 = @('MAKEARRAY fractional columns', '=MAKEARRAY(1,2.9,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B30 = @('MAKEARRAY subunit fractional rows', '=MAKEARRAY(0.5,2,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B31 = @('MAKEARRAY subunit fractional columns', '=MAKEARRAY(2,0.5,LAMBDA(rowIndex,colIndex,10*rowIndex+colIndex))')
    B32 = @('MAP 2x3 and 3x2 with paired errors, left operand first', '=MAP(G2:I3,K2:L4,LAMBDA(lhs,rhs,lhs+rhs))')
    B36 = @('MAP same inputs, right operand first', '=MAP(G2:I3,K2:L4,LAMBDA(lhs,rhs,rhs+lhs))')
    B40 = @('BYROW non-scalar return', '=BYROW({1,2;3,4},LAMBDA(items,items))')
    B41 = @('BYCOL non-scalar return', '=BYCOL({1,2;3,4},LAMBDA(items,items))')
}
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelProcessId = 0
    [void][ExcelOracleWindow]::GetWindowThreadProcessId([IntPtr]([long]$excel.Hwnd), [ref]$excelProcessId)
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
    $caller = $book.Worksheets.Item(1)
    $caller.Name = 'Cases'
    $rates = $book.Worksheets.Add([Type]::Missing, $caller)
    $rates.Name = 'Rates (FY26)'
    # Names.Add uses a different parser from Formula2. Seed just the three
    # defined names in a blank Excel file, then let Excel parse them on open.
    $rates.Move([Type]::Missing, $caller)
    $book.SaveAs($seedPath, 51, [Type]::Missing, [Type]::Missing, $false, $false, 1, 2, $false)
    $book.Close($false)
    $book = $null
    $seedZip = [IO.Compression.ZipFile]::Open($seedPath, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $entry = $seedZip.GetEntry('xl/workbook.xml')
        $reader = [IO.StreamReader]::new($entry.Open())
        try { [xml]$seed = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $ns = $seed.DocumentElement.NamespaceURI
        $names = $seed.CreateElement('definedNames', $ns)
        $definitions = @(
            @{ name = 'fn'; localSheetId = '1'; formula = '_xlfn.LAMBDA(_xlpm.item,_xlpm.item+100)' }
            @{ name = 'seedValue'; formula = '40' }
            @{ name = 'addSeed'; formula = '_xlfn.LAMBDA(_xlpm.item,_xlpm.item+seedValue)' }
        )
        foreach ($definition in $definitions) {
            $name = $seed.CreateElement('definedName', $ns)
            $name.SetAttribute('name', $definition.name)
            if ($definition.ContainsKey('localSheetId')) {
                $name.SetAttribute('localSheetId', $definition.localSheetId)
            }
            $name.InnerText = $definition.formula
            [void]$names.AppendChild($name)
        }
        [void]$seed.DocumentElement.InsertAfter($names, $seed.workbook.sheets)
        $entry.Delete()
        $stream = $seedZip.CreateEntry('xl/workbook.xml').Open()
        try { $seed.Save($stream) } finally { $stream.Dispose() }
    } finally {
        $seedZip.Dispose()
    }
    $book = $excel.Workbooks.Open($seedPath, 0, $true)
    $caller = $book.Worksheets.Item('Cases')
    $rates = $book.Worksheets.Item('Rates (FY26)')
    $loadedNames = @($book.Names | ForEach-Object { $_.Name })
    foreach ($requiredName in @("'Rates (FY26)'!fn", 'seedValue', 'addSeed')) {
        if ($loadedNames -notcontains $requiredName) { throw "Excel did not load the name $requiredName." }
    }

    $caller.Range('A1').Value2 = 'Case'
    $caller.Range('B1').Value2 = 'Result'
    $caller.Range('G1').Value2 = 'MAP left'
    $caller.Range('K1').Value2 = 'MAP right'
    $rates.Range('A1').Value2 = 'Worksheet-local fn adds 100'
    $caller.Range('A:A').ColumnWidth = 64
    $caller.Range('B:D').ColumnWidth = 14
    $caller.Range('A1:L1').Font.Bold = $true
    $inputs = [ordered]@{
        G2 = '=10'; H2 = '=1/0'; I2 = '=30'
        G3 = '=NA()'; H3 = '=50'; I3 = '=VALUE("bad")'
        K2 = '=1'; L2 = '=#REF!'
        K3 = '=2'; L3 = '=SQRT(-1)'
        K4 = '=3'; L4 = '=4'
    }
    foreach ($address in $inputs.Keys) { $caller.Range($address).Formula2 = $inputs[$address] }
    foreach ($address in $cases.Keys) {
        $caller.Range($address.Replace('B', 'A')).Value2 = $cases[$address][0]
        $caller.Range($address).Formula2 = $cases[$address][1]
    }
    $caller.Activate()
    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { throw 'Excel did not report calculation complete.' }

    foreach ($address in $cases.Keys) {
        $cell = $caller.Range($address)
        $range = $cell
        if ($cell.HasSpill) { $range = $cell.SpillingToRange }
        $cells = foreach ($result in $range.Cells) {
            $resultAddress = $result.Address($false, $false)
            $value = $result.Value2
            if ($value -is [System.Runtime.InteropServices.ErrorWrapper]) { $value = $value.ErrorCode }
            $errorType = if ($value -is [int] -and $value -lt 0) {
                $caller.Evaluate("ERROR.TYPE($resultAddress)")
            }
            if ($null -ne $errorType -and $errorType -lt 1) {
                throw "Excel could not report ERROR.TYPE at $resultAddress."
            }
            [ordered]@{ address = $resultAddress; text = $result.Text; value2 = $value; errorType = $errorType }
        }
        $native += [ordered]@{
            anchor = $address
            case = $cases[$address][0]
            assignedFormula2 = $cases[$address][1]
            readbackFormula2 = $cell.Formula2
            spill = if ($cell.HasSpill) { $range.Address($false, $false) }
            cells = @($cells)
        }
    }
    $book.RemovePersonalInformation = $true
    # Excel writes the original file and cache. The extraction below opens the ZIP read-only.
    $book.SaveAs($xlsx, 51, [Type]::Missing, [Type]::Missing, $false, $false, 1, 2, $false, [Type]::Missing, [Type]::Missing, $true)
} finally {
    try { if ($null -ne $book) { $book.Close($false) } } finally {
        try { if ($owned) { $excel.Quit() } } finally {
            if (Test-Path -LiteralPath $seedPath) { Remove-Item -LiteralPath $seedPath }
        }
    }
}

$zip = [IO.Compression.ZipFile]::OpenRead($xlsx)
try {
    function Read-Part($entry) {
        $reader = [IO.StreamReader]::new($entry.Open())
        try { $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    [xml]$workbookXml = Read-Part ($zip.GetEntry('xl/workbook.xml'))
    [xml]$relationships = Read-Part ($zip.GetEntry('xl/_rels/workbook.xml.rels'))
    $caseSheet = $workbookXml.workbook.sheets.sheet | Where-Object name -eq 'Cases'
    $sheetRelationId = $caseSheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $sheetRelation = $relationships.Relationships.Relationship | Where-Object Id -eq $sheetRelationId
    [xml]$sheet = Read-Part ($zip.GetEntry("xl/$($sheetRelation.Target)"))
    $metadataParts = [ordered]@{}
    foreach ($entry in $zip.Entries) {
        if ($entry.FullName -match '^xl/(metadata\.xml$|richData/.*\.xml$)') {
            $metadataParts[$entry.FullName] = Read-Part $entry
        }
    }
    foreach ($case in $native) {
        foreach ($result in $case.cells) {
            $saved = $sheet.SelectSingleNode("//*[local-name()='c' and @r='$($result.address)']")
            if ($null -eq $saved -or $null -eq $saved.SelectSingleNode("./*[local-name()='v']")) {
                throw "Missing original cache at $($result.address)."
            }
            $result['savedCellXml'] = $saved.OuterXml
        }
    }
    $provenance = [ordered]@{
        workbook = [IO.Path]::GetFileName($xlsx)
        sha256 = (Get-FileHash -LiteralPath $xlsx -Algorithm SHA256).Hash.ToLowerInvariant()
        capturedUtc = [DateTime]::UtcNow.ToString('o')
        excel = $appInfo
        procedure = 'Defined-name-only seed, native Range.Formula2 assignment, Application.CalculateFullRebuild, original Workbook.SaveAs (51), read-only ZIP cache extraction'
        definedNamesXml = $workbookXml.workbook.definedNames.OuterXml
        mapInputCellsXml = @(
            foreach ($address in $inputs.Keys) {
                $sheet.SelectSingleNode("//*[local-name()='c' and @r='$address']").OuterXml
            }
        )
        cases = $native
        metadataParts = $metadataParts
    }
    $provenance | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $output 'ExcelLambdaOracle.json') -Encoding UTF8
} finally {
    $zip.Dispose()
}
