[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $OutputDirectory) {
    throw 'Specify a new output directory to preserve existing originals.'
}
$outputPath = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$probes = [System.Collections.Generic.List[object]]::new()
$files = [System.Collections.Generic.List[object]]::new()
$objects = [System.Collections.Generic.List[object]]::new()

function Add-Table($Sheet, $Address, $Name, [string[]] $Headers, [int] $FirstRow, [int] $FirstColumn) {
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        $Sheet.Cells.Item($FirstRow, $FirstColumn + $i).Value2 = $Headers[$i]
    }
    $table = $Sheet.ListObjects.Add(1, $Sheet.Range($Address), $null, 1)
    $table.Name = $Name
    # Assign the actual ListColumn names as well. Capture the effective names at every save.
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        $table.ListColumns.Item($i + 1).Name = $Headers[$i]
    }
    return ,$table
}

function Add-Probe($Id, $Sheet, $Address, $InputFormula) {
    $cell = $Sheet.Range($Address)
    $record = [ordered]@{
        id = $Id
        sheet = $Sheet.Name
        cell = $Address
        input = $InputFormula
        outcome = 'accepted'
    }
    try {
        $cell.Formula2 = $InputFormula
    } catch {
        $record.outcome = 'rejected'
        $exceptions = @()
        for ($exception = $_.Exception; $null -ne $exception; $exception = $exception.InnerException) {
            $exceptions += [ordered]@{
                type = $exception.GetType().FullName
                hresult = ('0x{0:X8}' -f $exception.HResult)
                message = $exception.Message
            }
        }
        if ('0x800A03EC' -notin $exceptions.hresult) { throw }
        $record.errors = $exceptions
    }
    $record.hasFormulaAfterEntry = [bool]$cell.HasFormula
    $record.formula2AfterEntry = if ($cell.HasFormula) { $cell.Formula2 }
    if ($record.outcome -eq 'accepted' -and -not $cell.HasFormula) {
        throw "Excel accepted $Id without storing a formula."
    }
    $probes.Add($record)
}

function Get-TableState($Table) {
    $body = $Table.DataBodyRange
    [ordered]@{
        name = $Table.Name
        range = $Table.Range.Address()
        showHeaders = [bool]$Table.ShowHeaders
        showTotals = [bool]$Table.ShowTotals
        listRowCount = $Table.ListRows.Count
        dataBody = if ($null -ne $body) { $body.Address() }
        columnNames = @(foreach ($column in $Table.ListColumns) { $column.Name })
    }
}

function Save-Original($File, $State, $BeforeFullRebuild = $null) {
    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { throw 'Excel calculation is still pending.' }
    $snapshot = [ordered]@{
        file = $File
        change = $State
        tables = @((Get-TableState $mainTable), (Get-TableState $emptyTable))
        beforeFullRebuild = $BeforeFullRebuild
        formula2 = [ordered]@{}
        definedName = $selectedQty.RefersTo
    }
    foreach ($probe in $probes) {
        if ($probe.outcome -eq 'accepted') {
            $snapshot.formula2[$probe.id] = $book.Worksheets.Item($probe.sheet).Range($probe.cell).Formula2
        }
    }
    $book.SaveAs((Join-Path $outputPath $File), 51)
    $files.Add($snapshot)
}

$excel = $null
$book = $null
$ownsExcel = $false
try {
    $excel = New-Object -ComObject Excel.Application
    if ($excel.Workbooks.Count -ne 0) { throw 'Expected an empty Excel COM instance.' }
    $ownsExcel = $true
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Add(-4167)
    $objects.Add($book)
    $excel.Calculation = -4105
    $excel.Iteration = $false
    $book.RemovePersonalInformation = $true
    $data = $book.Worksheets.Item(1)
    $data.Name = 'Table Data'
    $checks = $book.Worksheets.Add()
    $checks.Name = 'Probes'
    $objects.Add($data)
    $objects.Add($checks)

    $headers = @('Qty', 'Bang!', "O'Brien", '[Box]', '#Data', '@Tag', 'City, State',
        'Start:End', 'Inner  Space', '  Edge  ', 'A1', 'RowShort', 'RowLong')
    $mainTable = Add-Table $data 'A4:M7' 'SelectorTable' $headers 4 1
    $objects.Add($mainTable)
    for ($row = 5; $row -le 7; $row++) {
        for ($column = 1; $column -le 11; $column++) {
            $data.Cells.Item($row, $column).Value2 = [double](10 * ($row - 4) + $column - 1)
        }
    }
    $mainTable.ShowTotals = $true
    $mainTable.ListColumns.Item(1).TotalsCalculation = 1

    $emptyTable = Add-Table $data 'U18:V19' 'EmptyTable' @('Qty', 'Description') 18 21
    $objects.Add($emptyTable)
    while ($emptyTable.ListRows.Count -gt 0) { $emptyTable.ListRows.Item(1).Delete() }
    if ($null -ne $emptyTable.DataBodyRange) { throw 'Expected an empty ListObject body.' }
    $selectedQty = $book.Names.Add('SelectedQty', '=SelectorTable[Qty]')
    $objects.Add($selectedQty)

    Add-Probe 'row-short-in-body' $data 'L5' '=[@Qty]'
    Add-Probe 'row-long-in-body' $data 'M5' '=[[#This Row],[Qty]]'
    Add-Probe 'row-qualified-outside-same-row' $data 'Q5' '=SelectorTable[@Qty]'
    Add-Probe 'row-short-outside-same-row' $data 'R5' '=[@Qty]'
    Add-Probe 'row-long-outside-same-row' $data 'S5' '=[[#This Row],[Qty]]'
    Add-Probe 'row-short-above-body' $data 'L3' '=[@Qty]'
    Add-Probe 'row-long-below-body' $data 'M10' '=[[#This Row],[Qty]]'
    Add-Probe 'row-qualified-above-body' $data 'Q3' '=SelectorTable[[#This Row],[Qty]]'
    Add-Probe 'row-qualified-below-body' $data 'Q10' '=SelectorTable[@Qty]'
    Add-Probe 'row-qualified-on-original-totals-row' $data 'Q8' '=SelectorTable[@Qty]'
    Add-Probe 'row-qualified-other-sheet' $checks 'F5' '=SelectorTable[@Qty]'
    Add-Probe 'row-unqualified-other-sheet' $checks 'G5' '=[@Qty]'
    Add-Probe 'row-long-unqualified-other-sheet' $checks 'H5' '=[[#This Row],[Qty]]'
    Add-Probe 'sheet-qualified-same-sheet' $data 'Q12' "=SUM('Table Data'!SelectorTable[Qty])"

    $cases = [ordered]@{
        'cross-sheet-direct' = '=SUM(SelectorTable[Qty])'
        'cross-sheet-lookup' = '=XLOOKUP(20,SelectorTable[Qty],SelectorTable[A1])'
        'cross-sheet-qualified' = '=SUM(''Table Data''!SelectorTable[Qty])'
        'cross-sheet-qualified-control' = '=SUM(''Table Data''!A5:A7)'
        'bang' = '=SUM(SelectorTable[Bang!])'
        'apostrophe-unescaped' = '=SUM(SelectorTable[O''Brien])'
        'apostrophe-escaped' = '=SUM(SelectorTable[O''''Brien])'
        'brackets-escaped' = '=SUM(SelectorTable[''[Box'']])'
        'hash-escaped' = '=SUM(SelectorTable[''#Data])'
        'hash-unescaped-selector' = '=SUM(SelectorTable[#Data])'
        'at-escaped' = '=SUM(SelectorTable[''@Tag])'
        'at-unescaped' = '=SUM(SelectorTable[@Tag])'
        'comma' = '=SUM(SelectorTable[City, State])'
        'colon' = '=SUM(SelectorTable[Start:End])'
        'interior-space' = '=SUM(SelectorTable[Inner  Space])'
        'interior-space-collapsed' = '=SUM(SelectorTable[Inner Space])'
        'edge-space' = '=SUM(SelectorTable[  Edge  ])'
        'edge-space-trimmed' = '=SUM(SelectorTable[Edge])'
        'a1-like' = '=SUM(SelectorTable[A1])'
        'headers-and-data-rows' = '=ROWS(SelectorTable[[#Headers],[#Data],[Qty]])'
        'headers-and-data-header' = '=INDEX(SelectorTable[[#Headers],[#Data],[Qty]],1)'
        'headers-and-data-first-value' = '=INDEX(SelectorTable[[#Headers],[#Data],[Qty]],2)'
        'data-and-totals-rows' = '=ROWS(SelectorTable[[#Data],[#Totals],[Qty]])'
        'data-and-totals-sum' = '=SUM(SelectorTable[[#Data],[#Totals],[Qty]])'
        'totals-only' = '=SUM(SelectorTable[[#Totals],[Qty]])'
        'headers-only' = '=SelectorTable[[#Headers],[Qty]]'
        'headers-boolean' = '=SelectorTable[[#Headers],[Qty]]="Qty"'
        'headers-bang' = '=SelectorTable[[#Headers],[Bang!]]'
        'column-span' = '=SUM(SelectorTable[[Qty]:[O''''Brien]])'
        'escaped-column-span' = '=SUM(SelectorTable[[''[Box'']]:[''@Tag]])'
        'headers-and-data-span' = '=ROWS(SelectorTable[[#Headers],[#Data],[Qty]:[O''''Brien]])*COLUMNS(SelectorTable[[#Headers],[#Data],[Qty]:[O''''Brien]])'
        'defined-name' = '=SUM(SelectedQty)'
        'let' = '=LET(selection,SelectorTable[Qty],SUM(selection))'
        'empty-implicit-sum' = '=SUM(EmptyTable[Qty])'
        'empty-rows' = '=ROWS(EmptyTable[[#Data],[Qty]])'
        'empty-explicit-data' = '=EmptyTable[[#Data],[Qty]]'
        'empty-all-rows' = '=ROWS(EmptyTable[[#All],[Qty]])'
        'empty-header' = '=EmptyTable[[#Headers],[Qty]]'
        'empty-totals' = '=EmptyTable[[#Totals],[Qty]]'
        'cross-sheet-qualified-with-probe-sheet-name' = '=SUM(Probes!SelectorTable[Qty])'
    }
    $row = 2
    foreach ($case in $cases.GetEnumerator()) {
        $checks.Range("A$row").Value2 = $case.Key
        Add-Probe $case.Key $checks "B$row" $case.Value
        $row++
    }

    if ($mainTable.Range.Address() -ne '$A$4:$M$8') {
        throw 'A probe unexpectedly extended the ListObject.'
    }
    Save-Original '01-original.xlsx' 'Three body rows, visible headers and SUM totals.'
    $mainTable.ShowTotals = $false
    $mainTable.Resize($data.Range('A4:M8'))
    $data.Range('A8').Value2 = 40.0
    $data.Range('B8').Value2 = 41.0
    $data.Range('C8').Value2 = 42.0
    $afterResize = $checks.Range('B2').Value2
    $mainTable.Name = 'RenamedTable'
    $mainTable.ListColumns.Item(1).Name = 'Units!'
    $mainTable.ShowTotals = $true
    $mainTable.ListColumns.Item(1).TotalsCalculation = 1
    $automatic = [ordered]@{
        'cross-sheet-direct-after-resize-before-rename' = $afterResize
        'cross-sheet-direct' = $checks.Range('B2').Value2
        'cross-sheet-direct-formula2' = $checks.Range('B2').Formula2
        'row-short-in-body-formula2' = $data.Range('L5').Formula2
        'defined-name-refers-to' = $selectedQty.RefersTo
    }
    Save-Original '02-renamed-resized.xlsx' 'Resize to four rows, add 40 to Qty, rename table and Qty, restore SUM totals.' $automatic
    $mainTable.ShowTotals = $false
    Save-Original '03-no-totals.xlsx' 'Hide the totals row only.'
    $mainTable.ShowHeaders = $false
    Save-Original '04-hidden-headers.xlsx' 'Hide the header row with totals still off.'

    $binaryPath = Join-Path $excel.Path 'EXCEL.EXE'
    $binary = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($binaryPath)
    $signature = Get-AuthenticodeSignature -LiteralPath $binaryPath
    [ordered]@{
        producer = 'Microsoft Excel for Windows'
        excelVersion = [string]$excel.Version
        excelBuild = [string]$excel.Build
        executableFileVersion = $binary.FileVersion
        executableProductVersion = $binary.ProductVersion
        executableSha256 = (Get-FileHash -LiteralPath $binaryPath -Algorithm SHA256).Hash.ToLowerInvariant()
        executableAuthenticodeStatus = [string]$signature.Status
        executableSigner = $signature.SignerCertificate.Subject
        replayPowerShellVersion = [string]$PSVersionTable.PSVersion
        replayScriptSha256 = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
        excelUiLanguageId = $excel.LanguageSettings.LanguageID(2)
        listSeparator = $excel.International(5)
        entryPoint = 'Range.Formula2'
        calculation = 'Automatic, iteration disabled, CalculateFullRebuild before each save'
        save = 'Workbook.SaveAs(path, 51)'
        generatedUtc = [DateTime]::UtcNow.ToString('o')
        probes = @($probes.ToArray())
        workbooks = @($files.ToArray())
    } | ConvertTo-Json -Depth 16 | Set-Content -LiteralPath (Join-Path $outputPath 'formula2-entry.json') -Encoding utf8
} finally {
    try {
        if ($null -ne $book) { $book.Close($false) }
    } finally {
        if ($ownsExcel) { $excel.Quit() }
        for ($i = $objects.Count - 1; $i -ge 0; $i--) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($objects[$i])
        }
        if ($null -ne $excel) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
        }
    }
}
