# Requires Windows desktop Excel with Formula2 and PowerShell 7.
# Example: pwsh -NoProfile -File ./Replay.ps1 -OutputDirectory ./new-capture
# The XLSX is the initial Excel SaveAs output. Verification only writes a
# temporary SaveCopyAs file, which is discarded after comparing the caches.
[CmdletBinding()]
param([string]$OutputDirectory = (Join-Path $PWD 'excel-formula-value-types-capture'))

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $OutputDirectory) {
    throw 'Choose a new output directory so the original capture cannot be overwritten.'
}
$output = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$original = Join-Path $output 'formula-value-types.xlsx'
$copy = Join-Path $output 'reopened-check.xlsx'
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Get-TypedValue($Cell) {
    $value = $Cell.Value2
    if ($null -eq $value) { return [ordered]@{ type = 'blank'; value = $null } }
    if ($value -is [bool]) { return [ordered]@{ type = 'boolean'; value = $value } }
    if ($value -is [string]) { return [ordered]@{ type = 'string'; value = $value } }
    if ($value -is [double]) {
        return [ordered]@{
            type = 'number'
            value = $value.ToString('R', $invariant)
            ieee754 = '{0:X16}' -f [BitConverter]::DoubleToInt64Bits($value)
        }
    }
    if ($value -is [Runtime.InteropServices.ErrorWrapper]) { $value = $value.ErrorCode }
    if ($value -is [int]) { return [ordered]@{ type = 'error'; value = $Cell.Text; hresult = $value } }
    throw "Unexpected Excel Value2 type: $($value.GetType().FullName)"
}

function Read-ZipXml($Zip, [string]$Path) {
    $entry = $Zip.GetEntry($Path)
    if ($null -eq $entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return [xml]$reader.ReadToEnd() }
    finally { $reader.Dispose() }
}

function Get-WorkbookHash([string]$Path) {
    $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try { return (Get-FileHash -InputStream $stream -Algorithm SHA256).Hash }
    finally { $stream.Dispose() }
}

function Read-RichValueErrors($Zip) {
    $metadata = Read-ZipXml $Zip 'xl/metadata.xml'
    $richValues = Read-ZipXml $Zip 'xl/richData/rdrichvalue.xml'
    $structures = Read-ZipXml $Zip 'xl/richData/rdrichvaluestructure.xml'
    $decoded = @{}
    if ($null -eq $metadata -or $null -eq $richValues -or $null -eq $structures) {
        return $decoded
    }

    $types = $metadata.GetElementsByTagName('metadataType')
    $future = $metadata.SelectSingleNode("//*[local-name()='futureMetadata' and @name='XLRICHVALUE']")
    $valueMetadata = $metadata.SelectSingleNode("//*[local-name()='valueMetadata']")
    if ($null -eq $future -or $null -eq $valueMetadata) { return $decoded }
    $blocks = $future.GetElementsByTagName('bk')
    $richRecords = $richValues.GetElementsByTagName('rv')
    $layouts = $structures.GetElementsByTagName('s')
    $i = 0
    foreach ($block in $valueMetadata.GetElementsByTagName('bk')) {
        $i++
        foreach ($record in $block.GetElementsByTagName('rc')) {
            if ($types.Item([int]$record.GetAttribute('t') - 1).GetAttribute('name') -ne 'XLRICHVALUE') { continue }
            $link = $blocks.Item([int]$record.GetAttribute('v')).SelectSingleNode(".//*[local-name()='rvb']")
            $rich = $richRecords.Item([int]$link.GetAttribute('i'))
            $layout = $layouts.Item([int]$rich.GetAttribute('s'))
            if ($layout.GetAttribute('t') -ne '_error') { continue }
            $fields = [ordered]@{}
            for ($k = 0; $k -lt $layout.ChildNodes.Count; $k++) {
                $fields[$layout.ChildNodes.Item($k).GetAttribute('n')] = $rich.ChildNodes.Item($k).InnerText
            }
            $decoded["$i"] = $fields
        }
    }
    return $decoded
}

function Read-Caches([string]$Path) {
    $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    $zip = [IO.Compression.ZipArchive]::new($stream, 'Read', $false)
    try {
        $manifest = Read-ZipXml $zip 'xl/workbook.xml'
        $relations = Read-ZipXml $zip 'xl/_rels/workbook.xml.rels'
        $strings = Read-ZipXml $zip 'xl/sharedStrings.xml'
        $targets = @{}
        foreach ($relation in $relations.DocumentElement.ChildNodes) {
            $targets[$relation.GetAttribute('Id')] = $relation.GetAttribute('Target')
        }
        $richErrors = Read-RichValueErrors $zip
        $cells = [ordered]@{}
        foreach ($sheet in $manifest.GetElementsByTagName('sheet')) {
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $target = $targets[$id]
            if ($target.StartsWith('/')) { $target = $target.TrimStart('/') }
            else { $target = "xl/$target" }
            $data = Read-ZipXml $zip $target
            foreach ($cell in $data.GetElementsByTagName('c')) {
                $formula = $cell.SelectSingleNode("*[local-name()='f']")
                $v = $cell.SelectSingleNode("*[local-name()='v']")
                $inline = $cell.SelectSingleNode("*[local-name()='is']")
                if ($null -eq $formula -and $null -eq $v -and $null -eq $inline) { continue }
                $type = $cell.GetAttribute('t')
                if ($type -eq '') { $type = 'n' }
                $entry = [ordered]@{ type = $type; value = $null }
                if ($null -ne $v) { $entry.value = $v.InnerText }
                if ($type -eq 's') {
                    $entry.value = $strings.GetElementsByTagName('si').Item([int]$entry.value).InnerText
                }
                if ($type -eq 'inlineStr') { $entry.value = $inline.InnerText }
                $valueMetadata = $cell.GetAttribute('vm')
                if ($richErrors.ContainsKey($valueMetadata)) { $entry.richError = $richErrors[$valueMetadata] }
                if ($null -ne $formula) {
                    $entry.cellMetadataIndex = $cell.GetAttribute('cm')
                    $entry.formula = $formula.InnerText
                    $entry.formulaType = $formula.GetAttribute('t')
                    $entry.formulaRange = $formula.GetAttribute('ref')
                }
                $cells["$($sheet.GetAttribute('name'))!$($cell.GetAttribute('r'))"] = $entry
            }
        }
        return $cells
    }
    finally { $zip.Dispose() }
}

function Get-CachePayloads($Cells) {
    $payloads = [ordered]@{}
    foreach ($address in $Cells.Keys) {
        $cell = $Cells[$address]
        $payload = [ordered]@{ type = $cell.type; value = $cell.value }
        if ($cell.Contains('richError')) { $payload.richError = $cell.richError }
        $payloads[$address] = $payload
    }
    return $payloads
}

function Get-Snapshot($Book, $Addresses, [switch]$Formula2) {
    $snapshot = [ordered]@{}
    foreach ($address in $Addresses) {
        $sheetName, $coordinate = $address -split '!', 2
        $cell = $Book.Worksheets.Item($sheetName).Range($coordinate)
        if ($Formula2) {
            $snapshot[$address] = if ($cell.HasFormula) { $cell.Formula2 } else { $null }
        }
        else { $snapshot[$address] = Get-TypedValue $cell }
    }
    return $snapshot
}

function Compare-Snapshots($Before, $After) {
    foreach ($address in ($Before.Keys + $After.Keys | Sort-Object -Unique)) {
        $left = $Before[$address] | ConvertTo-Json -Compress
        $right = $After[$address] | ConvertTo-Json -Compress
        if ($left -cne $right) {
            [ordered]@{ cell = $address; before = $Before[$address]; after = $After[$address] }
        }
    }
}

function Add-Case($Sheet, [int]$Row, [string]$Label, [string]$Formula) {
    $Sheet.Range("A$Row").Value2 = $Label
    $Sheet.Range("B$Row").Formula2 = $Formula
}

$excel = New-Object -ComObject Excel.Application
if ($excel.Workbooks.Count -ne 0) {
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    throw 'Expected a fresh Excel automation instance.'
}
$book = $null
$reopened = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $binary = (Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo
    $build = [ordered]@{
        version = $excel.Version
        build = $excel.Build
        exeFileVersion = $binary.FileVersion
        exeProductVersion = $binary.ProductVersion
        operatingSystem = $excel.OperatingSystem
        uiLanguageLcid = $excel.LanguageSettings.LanguageID(2)
        capturedUtc = [DateTime]::UtcNow.ToString('o')
    }

    $book = $excel.Workbooks.Add(-4167)
    $excel.Calculation = -4135 # xlCalculationManual
    $excel.CalculateBeforeSave = $false
    $book.Date1904 = $false
    $book.PrecisionAsDisplayed = $false
    $inputs = $book.Worksheets.Item(1)
    $inputs.Name = 'Inputs'
    $matrix = $book.Worksheets.Add([Type]::Missing, $inputs)
    $matrix.Name = 'Information'
    $parity = $book.Worksheets.Add([Type]::Missing, $matrix)
    $parity.Name = 'Parity'
    $xor = $book.Worksheets.Add([Type]::Missing, $parity)
    $xor.Name = 'XOR'
    $errors = $book.Worksheets.Add([Type]::Missing, $xor)
    $errors.Name = 'Errors'

    foreach ($sheet in @($inputs, $matrix, $parity, $xor, $errors)) {
        $sheet.Columns.Item('A').ColumnWidth = 42
        $sheet.Columns.Item('A').NumberFormat = '@'
        $sheet.Columns.Item('B:K').ColumnWidth = 21
        $sheet.Rows.Item(1).Font.Bold = $true
    }

    $inputs.Range('A1').Value2 = 'Input'
    $inputs.Range('B1').Value2 = 'Value'
    $inputCases = @(
        @{ label = 'Number'; value = [double]42 }
        @{ label = 'Boolean TRUE' }
        @{ label = 'Boolean FALSE' }
        @{ label = 'Date-formatted serial'; value = [double]45293; format = 'yyyy-mm-dd' }
        @{ label = 'Numeric text'; value = '42'; format = '@' }
        @{ label = 'Plain text'; value = 'hello' }
        @{ label = 'Formula-returned empty string'; formula = '=""' }
        @{ label = 'True blank' }
        @{ label = 'Formula-returned numeric text'; formula = '=TEXT(42,"0")' }
        @{ label = 'Formula-returned plain text'; formula = '=LOWER("HELLO")' }
        @{ label = 'Boolean TRUE text'; value = 'TRUE'; format = '@' }
        @{ label = 'Boolean FALSE text'; value = 'FALSE'; format = '@' }
    )
    for ($i = 0; $i -lt $inputCases.Count; $i++) {
        $row = $i + 2
        $case = $inputCases[$i]
        $inputs.Range("A$row").Value2 = $case.label
        $cell = $inputs.Range("B$row")
        if ($case.ContainsKey('format')) { $cell.NumberFormat = $case.format }
        if ($case.ContainsKey('value')) {
            if ($case.value -is [double]) { $cell.Value2 = [double]$case.value }
            else { $cell.Value2 = [string]$case.value }
        }
        if ($case.ContainsKey('formula')) { $cell.Formula2 = $case.formula }
    }
    # Store real logical constants independently of the direct TRUE/FALSE formulas.
    $inputs.Range('B3').Value2 = $true
    $inputs.Range('B4').Value2 = $false
    $inputs.Range('D1').Value2 = 'Mixed range'
    $inputs.Range('D2').Value2 = 'invalid'
    $inputs.Range('D4').Value2 = $true
    $inputs.Range('D5').Value2 = [double]2
    $inputs.Range('D6').Formula2 = '=1/0'
    $inputs.Range('E1').Value2 = 'Text and blanks'
    $inputs.Range('E2').NumberFormat = '@'
    $inputs.Range('E2').Value2 = 'TRUE'
    $inputs.Range('E4').Formula2 = '=""'
    $inputs.Range('G1').Value2 = 'Computed spill'
    $inputs.Range('G2').Formula2 = '=VSTACK(1,TRUE,"42","",1/0)'
    $inputs.Range('H1').Value2 = 'Computed one-element control'
    $inputs.Range('H2').Formula2 = '=FILTER({2;3},{TRUE;FALSE})'

    $errors.Range('A1').Value2 = 'Native source'
    $errors.Range('B1').Value2 = 'Source value'
    $errors.Range('C1').Value2 = 'ERROR.TYPE(reference)'
    $errors.Range('D1').Value2 = 'ERROR.TYPE(expression)'
    $errorCases = @(
        @{ label = '#NULL!'; expr = 'SUM(Inputs!B2:B3 Inputs!D2:D3)'; code = 1 }
        @{ label = '#DIV/0!'; expr = '1/0'; code = 2 }
        @{ label = '#VALUE!'; expr = '"invalid"+1'; code = 3 }
        @{ label = '#REF!'; expr = 'INDEX(Inputs!B2:B3,3)'; code = 4 }
        @{ label = '#NAME?'; expr = 'UndefinedF542Name'; code = 5 }
        @{ label = '#NUM!'; expr = 'SQRT(-1)'; code = 6 }
        @{ label = '#N/A'; expr = 'NA()'; code = 7 }
        @{ label = '#GETTING_DATA'; expr = '#GETTING_DATA'; code = 8 }
        @{ label = '#SPILL!'; expr = 'SEQUENCE(2)'; code = 9 }
        @{ label = '#CALC!'; expr = 'FILTER({2;3},{FALSE;FALSE})'; code = 14 }
    )
    for ($i = 0; $i -lt $errorCases.Count; $i++) {
        $row = 2 + 3 * $i
        $case = $errorCases[$i]
        Add-Case $errors $row $case.label "=$($case.expr)"
        $errors.Range("C$row").Formula2 = "=ERROR.TYPE(B$row)"
        if ($case.label -eq '#SPILL!') {
            $errors.Range("B$($row + 1)").Value2 = 'Deliberate blocker'
        }
        else { $errors.Range("D$row").Formula2 = "=ERROR.TYPE($($case.expr))" }
    }

    $matrix.Range('A1').Value2 = 'Argument'
    $functions = @('N', 'TYPE', 'ERROR.TYPE', 'ISEVEN', 'ISODD', 'ISNONTEXT')
    for ($i = 0; $i -lt $functions.Count; $i++) {
        $matrix.Cells.Item(1, $i + 2).Value2 = $functions[$i]
    }
    $arguments = [ordered]@{
        'Direct number' = '42'
        'Direct TRUE' = 'TRUE'
        'Direct FALSE' = 'FALSE'
        'Direct date expression' = 'DATE(2024,1,2)'
        'Direct numeric text' = '"42"'
        'Direct plain text' = '"hello"'
        'Direct empty string' = '""'
        'Omitted argument' = ''
        'Direct formula-returned numeric text' = 'TEXT(42,"0")'
        'Direct formula-returned plain text' = 'LOWER("HELLO")'
        'Direct error expression' = '1/0'
        'Reference to mixed range' = 'Inputs!D2:D5'
        'Reference to mixed range with error' = 'Inputs!D2:D6'
        'Reference to range of text and blanks' = 'Inputs!E2:E4'
        'One-cell range' = 'Inputs!B2:B2'
        'One-cell range containing true blank' = 'Inputs!B9:B9'
        'Inline numeric array' = '{1;2}'
        'Inline mixed array' = '{1;TRUE;"42";"";#N/A}'
        'Inline one-element number' = '{42}'
        'Inline one-element empty text' = '{""}'
        'Computed numeric array' = 'SEQUENCE(3)'
        'Computed mixed array' = 'VSTACK(1,TRUE,"42","",1/0)'
        'Computed array of comparisons' = 'SEQUENCE(3)>1'
        'Computed one-element numeric array' = 'FILTER({2;3},{TRUE;FALSE})'
        'Computed one-element text array' = 'FILTER({"42";"x"},{TRUE;FALSE})'
        'Reference to computed spill' = 'Inputs!G2#'
        'Reference to one-element spill' = 'Inputs!H2#'
        'Reference to spill anchor alone' = 'Inputs!G2'
    }
    for ($i = 0; $i -lt $inputCases.Count; $i++) {
        $arguments.Add("Reference: $($inputCases[$i].label)", "Inputs!B$($i + 2)")
    }
    for ($i = 0; $i -lt $errorCases.Count; $i++) {
        $arguments.Add("Reference: $($errorCases[$i].label)", "Errors!B$(2 + 3 * $i)")
    }
    $row = 2
    foreach ($case in $arguments.GetEnumerator()) {
        $matrix.Range("A$row").Value2 = $case.Key
        for ($i = 0; $i -lt $functions.Count; $i++) {
            $name = $functions[$i]
            if ($case.Value -eq '') {
                # A sole omitted slot is rejected for some functions. Record
                # native parser rejection separately from any calculated error.
                try { $matrix.Cells.Item($row, $i + 2).Formula2 = "=$name()" }
                catch [Runtime.InteropServices.COMException] {
                    $matrix.Cells.Item($row, $i + 2).Value2 = 'Formula2 rejected'
                }
            }
            else { $matrix.Cells.Item($row, $i + 2).Formula2 = "=$name($($case.Value))" }
        }
        $row += 6
    }

    $parity.Range('A1').Value2 = 'Number or numeric expression'
    $parity.Range('B1').Value2 = 'Excel input'
    $parity.Range('C1').Value2 = 'ISEVEN(reference)'
    $parity.Range('D1').Value2 = 'ISODD(reference)'
    $parity.Range('E1').Value2 = 'ISEVEN(direct)'
    $parity.Range('F1').Value2 = 'ISODD(direct)'
    $parityCases = @(
        '0', '1', '2', '-1', '-2', '0.999', '1.999', '2.999', '-0.999', '-1.999', '-2.999',
        '2^31-1', '2^31', '2^31+1', '-(2^31+1)',
        '2^32-1', '2^32', '2^32+1', '-(2^32+1)',
        '2^52-1', '2^52', '2^52+1', '2^52+2',
        '2^53-2', '2^53-1', '2^53', '2^53+1', '2^53+2', '2^53+4',
        '-(2^53-1)', '-(2^53)', '-(2^53+1)', '-(2^53+2)',
        '2^63-1024', '2^63', '2^63+2048', '-(2^63)',
        '9007199254740991', '9007199254740992', '9007199254740993', '9007199254740994'
    )
    for ($i = 0; $i -lt $parityCases.Count; $i++) {
        $row = $i + 2
        $expr = $parityCases[$i]
        Add-Case $parity $row "Expression $expr" "=$expr"
        $parity.Range("C$row").Formula2 = "=ISEVEN(B$row)"
        $parity.Range("D$row").Formula2 = "=ISODD(B$row)"
        $parity.Range("E$row").Formula2 = "=ISEVEN($expr)"
        $parity.Range("F$row").Formula2 = "=ISODD($expr)"
    }
    foreach ($number in [double[]]@(9007199254740991, 9007199254740992, 9007199254740994, -9007199254740991, -9007199254740994)) {
        $row++
        $parity.Range("A$row").Value2 = "Value2 double $($number.ToString('R', $invariant))"
        $parity.Range("B$row").Value2 = [double]$number
        $parity.Range("C$row").Formula2 = "=ISEVEN(B$row)"
        $parity.Range("D$row").Formula2 = "=ISODD(B$row)"
    }

    $xor.Range('A1').Value2 = 'Case'
    $xor.Range('B1').Value2 = 'XOR'
    $xorCases = [ordered]@{
        'Single TRUE' = 'TRUE'
        'Single FALSE' = 'FALSE'
        'All FALSE' = 'FALSE,FALSE'
        'Odd TRUE with multiple arguments' = 'TRUE,FALSE,TRUE,TRUE'
        'Even TRUE with multiple arguments' = 'TRUE,FALSE,TRUE'
        'Zero' = '0'
        'Negative number' = '-2'
        'Fraction' = '0.25'
        'Numeric parity' = '0,-2,0.25'
        'Direct Boolean strings, mixed case' = '"true","FaLsE"'
        'Direct invalid string' = '"invalid"'
        'Direct invalid string with TRUE' = 'TRUE,"invalid"'
        'Direct numeric string' = '"1"'
        'Direct empty string' = '""'
        'Two omitted slots' = ','
        'Interior omitted slot' = 'TRUE,,TRUE'
        'Leading and trailing omitted slots' = ',TRUE,'
        'Referenced numeric text' = 'Inputs!B6'
        'Referenced Boolean text' = 'Inputs!B12'
        'Referenced true blank' = 'Inputs!B9'
        'Referenced empty-string result' = 'Inputs!B8'
        'Referenced Boolean and date serial' = 'Inputs!B3,Inputs!B5'
        'Mixed range with text and blank' = 'Inputs!D2:D5'
        'Mixed range with text and blank, one TRUE' = 'Inputs!D2:D4'
        'Range of text and blanks' = 'Inputs!E2:E4'
        'Mixed range with error' = 'Inputs!D2:D6'
        'Direct error after TRUE' = 'TRUE,1/0'
        'Boolean inline array, odd' = '{TRUE;FALSE;TRUE;TRUE}'
        'Numeric inline array, even' = '{0;1;-2;0}'
        'Mixed inline array' = '{"invalid";"";TRUE;0}'
        'Text-only inline array' = '{"TRUE";"FALSE";"invalid"}'
        'Inline array including an error' = '{TRUE;#N/A;FALSE}'
        'One-element inline Boolean' = '{TRUE}'
        'One-element inline string' = '{"TRUE"}'
        'Comparison arrays, odd' = 'SEQUENCE(4)>1'
        'Comparison arrays, even' = '{1;2;3;4}>2'
        'Comparison of an input range' = 'Inputs!D4:D5>0'
        'One-element computed array' = 'FILTER({TRUE;FALSE},{TRUE;FALSE})'
        'Computed mixed array' = 'VSTACK("invalid","",TRUE,0)'
        'Computed spill containing error' = 'Inputs!G2#'
        'Reference to one-element spill' = 'Inputs!H2#'
    }
    $row = 2
    foreach ($case in $xorCases.GetEnumerator()) {
        Add-Case $xor $row $case.Key "=XOR($($case.Value))"
        $row++
    }

    $matrix.Activate()
    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { throw 'Excel did not finish CalculateFullRebuild.' }
    for ($i = 0; $i -lt $errorCases.Count; $i++) {
        $row = 2 + 3 * $i
        $case = $errorCases[$i]
        $source = Get-TypedValue $errors.Range("B$row")
        if ($source.type -ne 'error' -or $source.value -cne $case.label -or
            $errors.Range("C$row").Value2 -ne $case.code -or
            ($case.label -ne '#SPILL!' -and $errors.Range("D$row").Value2 -ne $case.code)) {
            throw "Unexpected native error observation at Errors!B$row for $($case.label): $($source | ConvertTo-Json -Compress); mapping $($errors.Range("C$row").Value2)"
        }
    }
    $book.SaveAs($original, 51) # xlOpenXMLWorkbook
    $originalHash = (Get-WorkbookHash $original)
    $originalCaches = Read-Caches $original
    $addresses = [string[]]($originalCaches.Keys + @('Inputs!B9', 'Inputs!D3', 'Inputs!E3') | Sort-Object -Unique)
    $originalLive = Get-Snapshot $book $addresses
    $anchors = [string[]]@($originalCaches.Keys | Where-Object { $originalCaches[$_].Contains('formula') })
    $originalFormulas = Get-Snapshot $book $anchors -Formula2
    $book.Close($false)
    $book = $null

    # An empty in-memory workbook retains manual calculation across the reopen.
    $book = $excel.Workbooks.Add(-4167)
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $false
    $reopened = $excel.Workbooks.Open($original, 0, $true)
    if ($excel.Calculation -ne -4135 -or -not $reopened.ReadOnly) {
        throw 'Expected a read-only reopen in manual calculation mode.'
    }
    $reopenedLive = Get-Snapshot $reopened $addresses
    $reopenedFormulas = Get-Snapshot $reopened $anchors -Formula2
    $reopened.SaveCopyAs($copy)
    $reopenedCaches = Read-Caches $copy
    if ((Get-WorkbookHash $original) -cne $originalHash) {
        throw 'The original Excel workbook changed during verification.'
    }

    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { throw 'Excel did not finish the verification recalculation.' }
    $rebuiltLive = Get-Snapshot $reopened $addresses
    $originalPayloads = Get-CachePayloads $originalCaches
    $reopenedPayloads = Get-CachePayloads $reopenedCaches
    $report = [ordered]@{
        excel = $build
        originalSha256 = $originalHash
        worksheetCellRecords = $originalCaches.Count
        nativeFormulaAnchors = $anchors.Count
        comparedValue2Cells = $addresses.Count
        value2Differences = @(Compare-Snapshots $originalLive $reopenedLive)
        rebuiltValue2Differences = @(Compare-Snapshots $originalLive $rebuiltLive)
        formula2Differences = @(Compare-Snapshots $originalFormulas $reopenedFormulas)
        savedCacheDifferences = @(Compare-Snapshots $originalPayloads $reopenedPayloads)
        changedXmlCellRecords = @(Compare-Snapshots $originalCaches $reopenedCaches).Count
        originalFormula2 = $originalFormulas
        originalValue2 = $originalLive
        originalSavedCells = $originalCaches
    }
    $report | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $output 'typed-capture.json') -Encoding utf8
    Remove-Item -LiteralPath $copy
    [ordered]@{
        excel = $report.excel
        originalSha256 = $originalHash
        worksheetCellRecords = $report.worksheetCellRecords
        nativeFormulaAnchors = $report.nativeFormulaAnchors
        comparedValue2Cells = $report.comparedValue2Cells
        value2Differences = $report.value2Differences.Count
        rebuiltValue2Differences = $report.rebuiltValue2Differences.Count
        formula2Differences = $report.formula2Differences.Count
        savedCacheDifferences = $report.savedCacheDifferences.Count
        changedXmlCellRecords = $report.changedXmlCellRecords
    } | ConvertTo-Json
}
finally {
    if ($null -ne $reopened) { $reopened.Close($false) }
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
