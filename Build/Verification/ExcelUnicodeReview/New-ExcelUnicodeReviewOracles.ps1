<#
.SYNOPSIS
Creates two original Windows desktop Excel workbooks and records their native caches.
.DESCRIPTION
Run in Windows PowerShell with Excel closed and a build exposing the writable
Workbook.CompatibilityVersion property. Each workbook is saved once by Excel.
Verification opens the resulting ZIP read-only and compares its caches to live COM.
.EXAMPLE
powershell -NoProfile -File .\New-ExcelUnicodeReviewOracles.ps1 -OutputDirectory D:\Scratch\ExcelUnicodeReview
#>
#Requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$compatUri = '{D14903EA-33C4-47F7-8F05-3474C54BE107}'
$compatNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion'
$errorValues = @{ 2007='#DIV/0!'; 2015='#VALUE!'; 2023='#REF!'; 2029='#NAME?'; 2036='#NUM!'; 2042='#N/A' }
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Assert-Equal($Actual, $Expected, [string] $Context) {
    if ($Actual -cne $Expected) { throw "$Context expected '$Expected', got '$Actual'." }
}

function Read-Part($Zip, [string] $Name) {
    $entry = $Zip.GetEntry($Name)
    if ($null -eq $entry) { throw "Missing $Name." }
    $reader = [IO.StreamReader]::new($entry.Open(), [Text.UTF8Encoding]::new($false, $true))
    try { $reader.ReadToEnd() }
    finally { $reader.Dispose() }
}

function Get-Compatibility([xml] $Workbook) {
    $namespace = $Workbook.DocumentElement.NamespaceURI
    foreach ($extension in $Workbook.GetElementsByTagName('ext', $namespace)) {
        if ($extension.GetAttribute('uri') -ceq $compatUri) {
            $node = $extension.GetElementsByTagName('version', $compatNamespace).Item(0)
            return [ordered]@{
                effectiveVersion = [int]$node.GetAttribute('setVersion')
                setVersion = $node.GetAttribute('setVersion')
                warnBelowVersion = $(if ($node.HasAttribute('warnBelowVersion')) { $node.GetAttribute('warnBelowVersion') })
            }
        }
    }
    # Excel's implicit workbook mode.
    [ordered]@{ effectiveVersion = 1; setVersion = $null; warnBelowVersion = $null }
}

function Get-CodeUnits([string] $Text) {
    ($Text.ToCharArray() | ForEach-Object { '{0:X4}' -f [int]$_ }) -join ' '
}

function ConvertFrom-Xstring([string] $Text) {
    [regex]::Replace($Text, '_x([0-9a-fA-F]{4})_', {
        param($match)
        [string][char][Convert]::ToInt32($match.Groups[1].Value, 16)
    })
}

function Get-Utf16Runs([string] $Text) {
    # Lossless run-length encoding for the long repeated-character controls.
    for ($i = 0; $i -lt $Text.Length; $i = $end) {
        $end = $i + 1
        while ($end -lt $Text.Length -and $Text[$end] -ceq $Text[$i]) { $end++ }
        [ordered]@{ unit = '{0:X4}' -f [int]$Text[$i]; count = $end - $i }
    }
}

function Get-FormulaObservation($Sheet, [string] $Address, [string] $Formula) {
    $cell = $Sheet.Range($Address)
    Assert-Equal $cell.Formula2 $Formula "$Address Formula2 round trip"
    $value = $cell.Value2
    if ($value -is [string]) {
        return [ordered]@{ type = 'str'; value = $value }
    }
    if ($value -is [Runtime.InteropServices.ErrorWrapper]) { $value = $value.ErrorCode }
    if ($value -is [int] -and $value -lt 0 -and $errorValues.ContainsKey($value -band 65535)) {
        return [ordered]@{ type = 'e'; value = $errorValues[$value -band 65535] }
    }
    if ($value -is [double]) { return [ordered]@{ type = 'n'; value = $value } }
    throw "Unexpected COM value at $Address."
}

function Read-FormulaCache([xml] $SheetXml, [string] $SheetText, [string] $Address, [string] $Label,
                           [string] $Formula, $Observed) {
    $ns = $SheetXml.DocumentElement.NamespaceURI
    $cells = $SheetXml.GetElementsByTagName('c', $ns)
    $cell = $cells | Where-Object { $_.GetAttribute('r') -ceq $Address }
    $f = $cell.GetElementsByTagName('f', $ns).Item(0)
    $v = $cell.GetElementsByTagName('v', $ns).Item(0)
    if ($null -eq $f -or $null -eq $v) { throw "$Address is missing its native formula or cache." }
    Assert-Equal ($f.InnerText -creplace '_xlfn\.', '') ($Formula.Substring(1)) "$Address saved formula"

    $t = $cell.GetAttribute('t')
    $kind = if ($t) { $t } else { 'n' }
    Assert-Equal $kind $Observed.type "$Address cache type"
    $record = [ordered]@{ cell = $Address; case = $Label; formula2 = $Formula; xmlTypeAttribute = $t; cacheType = $kind }
    # Read the saved cell lexically after locating and checking its XML nodes.
    $raw = [regex]::Match($SheetText, '(?s)<c\b(?=[^>]*\br="' + $Address + '")[^>]*>.*?</c>').Value
    if (!$raw) { throw "Could not locate exact $Address markup." }
    $cache = $v.InnerText
    if ($cache.Length -le 128) {
        $record.xmlCell = $raw
        $record.xmlValue = $cache
    } else {
        $record.xmlFormula = $f.InnerText
        $record.xmlValueLength = $cache.Length
    }
    if ($kind -eq 'str') {
        $decoded = ConvertFrom-Xstring $cache
        $record.singlePassXstringMatchesCom = [string]::Equals($decoded, $Observed.value, [StringComparison]::Ordinal)
        if ($cache.Length -le 128) {
            $record.comUtf16 = Get-CodeUnits $Observed.value
            $record.xmlSinglePassUtf16 = Get-CodeUnits $decoded
        } else {
            $record.comUtf16Runs = @(Get-Utf16Runs $Observed.value)
            $record.xmlSinglePassUtf16Runs = @(Get-Utf16Runs $decoded)
        }
        # The two escape-prefix probes may expose a collision in Excel's own saved token.
        if (!$record.singlePassXstringMatchesCom -and $Label -notin @('MID escape prefix','REPLACE escape prefix')) {
            throw "$Address single-pass decoded cache differs from Excel COM."
        }
    } elseif ($kind -eq 'n') {
        Assert-Equal ([double]::Parse($cache, $invariant)) $Observed.value "$Address numeric cache"
    } else {
        Assert-Equal $cache $Observed.value "$Address error cache"
    }
    $record
}

function Add-CategoryChart($Sheet) {
    $chartObject = $Sheet.ChartObjects().Add(275, 60, 300, 160)
    $chart = $chartObject.Chart
    $chart.ChartType = 51  # xlColumnClustered
    $series = $chart.SeriesCollection().NewSeries()
    $series.Formula = '=SERIES("Value",Unicode!$D$2:$D$3,Unicode!$E$2:$E$3,1)'
}

function Read-CategoryCache($Zip, [string[]] $SourceUnits) {
    $part = 'xl/charts/chart1.xml'
    $raw = Read-Part $Zip $part
    [xml] $xml = $raw
    $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
    $reference = $xml.SelectSingleNode('//c:cat/c:strRef', $ns)
    $formula = $reference.SelectSingleNode('c:f', $ns).InnerText
    Assert-Equal $formula 'Unicode!$D$2:$D$3' 'Chart category source'
    $cache = $reference.SelectSingleNode('c:strCache', $ns)
    Assert-Equal $cache.SelectSingleNode('c:ptCount', $ns).GetAttribute('val') '2' 'Chart category count'
    $points = $cache.SelectNodes('c:pt', $ns)
    Assert-Equal $points.Count 2 'Chart cache point count'
    $tokens = for ($i = 0; $i -lt $points.Count; $i++) {
        $point = $points.Item($i)
        $value = $point.SelectSingleNode('c:v', $ns).InnerText
        $decodedUnits = Get-CodeUnits (ConvertFrom-Xstring $value)
        Assert-Equal $decodedUnits $SourceUnits[$i] 'Chart category UTF-16'
        Assert-Equal $point.GetAttribute('idx') ([string]$i) 'Chart category index'
        [ordered]@{
            index = $i
            sourceComUtf16 = $SourceUnits[$i]
            xmlValue = $value
            xmlSinglePassUtf16 = $decodedUnits
        }
    }
    $exact = [regex]::Match($raw, '(?s)<c:strCache>.*?</c:strCache>').Value
    if (!$exact) { throw 'Could not locate exact chart strCache markup.' }
    [ordered]@{ part = $part; reference = $formula; xmlStrCache = $exact; points = @($tokens) }
}

function Read-LiteralCategory($Zip, [xml] $SheetXml, [string] $Expected) {
    $ns = $SheetXml.DocumentElement.NamespaceURI
    $cell = $SheetXml.GetElementsByTagName('c', $ns) | Where-Object { $_.GetAttribute('r') -ceq 'D3' }
    Assert-Equal $cell.GetAttribute('t') 's' 'Literal category cache type'
    $index = [int]$cell.GetElementsByTagName('v', $ns).Item(0).InnerText
    $raw = Read-Part $Zip 'xl/sharedStrings.xml'
    [xml] $xml = $raw
    $entry = $xml.GetElementsByTagName('si', $ns).Item($index)
    $token = $entry.GetElementsByTagName('t', $ns).Item(0).InnerText
    Assert-Equal (ConvertFrom-Xstring $token) $Expected 'Literal category shared string'
    $exact = [regex]::Matches($raw, '(?s)<si>.*?</si>')[$index].Value
    if (!$exact) { throw 'Could not locate exact literal shared-string markup.' }
    [ordered]@{ cell = 'D3'; cacheType = 's'; index = $index; xmlSharedString = $exact; comUtf16 = Get-CodeUnits $Expected }
}

function Write-Oracle([int] $Version) {
    $file = "unicode-review-v$Version.xlsx"
    $path = Join-Path $output $file
    $observed = [ordered]@{}
    $book = $excel.Workbooks.Add(-4167)  # xlWBATWorksheet
    try {
        $book.CompatibilityVersion = $Version
        $comVersion = $book.CompatibilityVersion
        Assert-Equal $comVersion $Version 'Excel COM compatibility version'
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Unicode'
        $sheet.Range('A:A').ColumnWidth = 45
        $sheet.Range('A:A').NumberFormat = '@'
        $sheet.Range('B:B').ColumnWidth = 22
        $sheet.Range('A1').Value2 = 'Case'
        $sheet.Range('B1').Value2 = 'Result'
        # D1 is deliberately untouched for the actual blank-cell cases.
        $sheet.Range('D2').Formula2 = '=UNICHAR(1)'
        $sheet.Range('D3').Value2 = '_x0041_'
        $sheet.Range('E2').Value2 = 1
        $sheet.Range('E3').Value2 = 2
        $row = 1
        foreach ($case in $cases.GetEnumerator()) {
            $row++
            $labelCell = $sheet.Range("A$row")
            $labelCell.Value2 = [string]$case.Key
            if ($labelCell.HasFormula) { throw "A$row must contain a literal case label." }
            Assert-Equal $labelCell.Value2 $case.Key "A$row case label"
            $sheet.Range("B$row").Formula2 = $case.Value
        }
        if ($null -ne $sheet.Range('D1').Value2) { throw 'D1 must be an untouched blank cell.' }
        Add-CategoryChart $sheet
        $excel.CalculateFullRebuild()
        Assert-Equal $excel.CalculationState 0 'Excel calculation state'
        $row = 1
        foreach ($case in $cases.GetEnumerator()) {
            $row++
            $observed["B$row"] = Get-FormulaObservation $sheet "B$row" $case.Value
        }
        $observed['D2'] = Get-FormulaObservation $sheet 'D2' '=UNICHAR(1)'
        $literal = $sheet.Range('D3').Value2
        Assert-Equal $literal '_x0041_' 'Literal category in COM'
        Assert-Equal (Get-CodeUnits $observed['D2'].value) '0001' 'UNICHAR category in COM'
        $categoryUnits = @((Get-CodeUnits $observed['D2'].value), (Get-CodeUnits $literal))
        $book.SaveAs($path, 51)  # xlOpenXMLWorkbook
    } finally { $book.Close($false) }

    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $compatibility = Get-Compatibility ([xml](Read-Part $zip 'xl/workbook.xml'))
        Assert-Equal $compatibility.effectiveVersion $Version 'Saved workbook compatibility version'
        $sheetText = Read-Part $zip 'xl/worksheets/sheet1.xml'
        [xml] $sheetXml = $sheetText
        $row = 1
        $records = @(
            foreach ($case in $cases.GetEnumerator()) {
                $row++
                Read-FormulaCache $sheetXml $sheetText "B$row" $case.Key $case.Value $observed["B$row"]
            }
            Read-FormulaCache $sheetXml $sheetText 'D2' 'Chart category UNICHAR control' '=UNICHAR(1)' $observed['D2']
        )
        Assert-Equal $records.Count ($cases.Count + 1) 'Verified formula cache count'
        $expectedLength = if ($Version -eq 1) { '2' } else { '1' }
        Assert-Equal $records[0].xmlValue $expectedLength 'Saved emoji LEN mode control'
        $literalCategory = Read-LiteralCategory $zip $sheetXml $literal
        $categoryCache = Read-CategoryCache $zip $categoryUnits
    } finally { $zip.Dispose() }
    [ordered]@{
        file = $file
        sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        compatibilityComValue = $comVersion
        compatibilityXml = $compatibility
        verifiedFormulaCacheCount = $records.Count
        formulas = $records
        literalCategoryCell = $literalCategory
        chart = $categoryCache
    }
}

$emoji = [char]::ConvertFromUtf32(0x1F600)
$cases = [ordered]@{
    'LEN emoji mode control' = '=LEN("{0}")' -f $emoji
    'MID escape prefix' = '=MID("_x0041{0}",1,7)' -f $emoji
    'REPLACE escape prefix' = '=REPLACE("_x0041{0}",8,1,"")' -f $emoji
    'SEARCH wildcard at 2' = '=SEARCH("*","{0}",2)' -f $emoji
    'SEARCH missing x at 3' = '=SEARCH("x","{0}",3)' -f $emoji
}

foreach ($function in @('SEARCH', 'FIND')) {
    foreach ($arguments in @('"","{0}"', '"",""', '"x",""', 'D1,"{0}"', '"",D1', '"x",D1', 'D1,D1')) {
        foreach ($start in @('', ',1')) {
            $formula = ('={0}({1}{2})' -f $function, $arguments, $start).Replace('{0}', $emoji)
            $cases.Add($formula, $formula)
        }
    }
    foreach ($source in @($emoji, 'ab')) {
        foreach ($start in @('0', '1', '1.1', '1.9', '2', '2.1', '2.9', '3', '3.1', '3.9', '4')) {
            $formula = '={0}("","{1}",{2})' -f $function, $source, $start
            if (!$cases.Contains($formula)) { $cases.Add($formula, $formula) }
        }
    }
    foreach ($start in @('0', '0.9', '1.1', '1.9', '2')) {
        $formula = '={0}("","",{1})' -f $function, $start
        $cases.Add($formula, $formula)
    }
}
foreach ($pattern in @('*', 'x')) {
    foreach ($start in @('1', '1.1', '1.9', '2', '2.1', '2.9', '3', '3.1', '3.9', '4')) {
        $formula = '=SEARCH("{0}","{1}",{2})' -f $pattern, $emoji, $start
        if ($formula -notin @($cases['SEARCH wildcard at 2'], $cases['SEARCH missing x at 3'])) {
            $cases.Add($formula, $formula)
        }
    }
}
$cases.Add('SEARCH wildcard with empty source', '=SEARCH("*","")')
$cases.Add('SEARCH wildcard with empty source at 1', '=SEARCH("*","",1)')
$cases.Add('REPT above limit', '=REPT("a",32768)')
$cases.Add('IFERROR around REPT above limit', '=IFERROR(REPT("a",32768),"overflow")')
$cases.Add('Concatenation above limit', '=REPT("a",20000)&REPT("b",20000)')
$cases.Add('REPT at limit', '=REPT("a",32767)')
$cases.Add('Concatenation at limit', '=REPT("a",20000)&REPT("b",12767)')
$cases.Add('Concatenation one over limit', '=REPT("a",20000)&REPT("b",12768)')

$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw 'Specify a new output directory.' }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Excel is already running. Use an idle Excel session.' }
[void][IO.Directory]::CreateDirectory($output)
$excel = New-Object -ComObject Excel.Application
$owned = $false
try {
    if ($excel.Workbooks.Count -ne 0 -or $excel.UserControl) { throw 'The Excel instance is already in use.' }
    $owned = $true
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    $result = [ordered]@{
        producer = 'Microsoft Excel for Windows desktop'
        version = [string]$excel.Version
        build = [string]$excel.Build
        fileVersion = (Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        generatedUtc = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
        priorEvidenceCommit = '1112235ca795b5639d3875165851eb8fee80b1e7'
        reviewBaseCommit = '3addce8c9aa6b008b24eea23733082c0b01c8d6d'
        generator = [IO.Path]::GetFileName($PSCommandPath)
        generatorSha256 = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
        method = 'COM Formula2, CalculateFullRebuild, Excel SaveAs format 51, read-only ZIP cache inspection'
        notation = 'xmlCell, xmlSharedString and xmlStrCache are exact saved markup. xmlValue is XML text after entity resolution. UTF-16 uses hexadecimal code units. Long worksheet caches use lossless code-unit runs alongside the original XLSX.'
        workbooks = @((Write-Oracle 1), (Write-Oracle 2))
    }
    $json = ConvertTo-Json -InputObject $result -Depth 14
    [IO.File]::WriteAllText((Join-Path $output 'unicode-review-result.json'), $json + [Environment]::NewLine)
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
