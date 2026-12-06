<#
.SYNOPSIS
Creates native Excel formula caches for workbook Compatibility Versions 1 and 2.
.DESCRIPTION
Run in Windows PowerShell with Excel closed and a build exposing the writable
Workbook.CompatibilityVersion COM property. Both workbooks are original
Excel SaveAs outputs. The ZIP files are opened read-only for verification.
.EXAMPLE
powershell -NoProfile -File Build/Verification/New-ExcelUnicodeCompatibilityOracles.ps1 -OutputDirectory D:\Scratch\ExcelUnicode
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$compatUri = '{D14903EA-33C4-47F7-8F05-3474C54BE107}'
$compatNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion'
$errorValues = @{ 2007='#DIV/0!'; 2015='#VALUE!'; 2023='#REF!'; 2029='#NAME?'; 2036='#NUM!'; 2042='#N/A' }

function Assert-Equal($Actual, $Expected, [string] $Context) {
    if ($Actual -cne $Expected) { throw "$Context expected '$Expected', got '$Actual'." }
}

function Read-Part($Zip, [string] $Name) {
    $stream = $Zip.GetEntry($Name).Open()
    try {
        $xml = [xml]::new()
        $xml.PreserveWhitespace = $true
        $xml.Load($stream)
        $xml
    } finally { $stream.Dispose() }
}

function Get-VersionNode([xml] $Workbook) {
    $me = $Workbook.DocumentElement.NamespaceURI
    foreach ($extension in $Workbook.GetElementsByTagName('ext', $me)) {
        if ($extension.GetAttribute('uri') -ceq $compatUri) {
            return $extension.GetElementsByTagName('version', $compatNamespace).Item(0)
        }
    }
}

function Get-Compatibility([xml] $Workbook) {
    $node = Get-VersionNode $Workbook
    if ($null -eq $node) {
        # Microsoft defines a workbook without this setting as Version 1.
        return [ordered]@{ effectiveVersion = 1; setVersion = $null; warnBelowVersion = $null }
    }
    [ordered]@{
        effectiveVersion = [int]$node.GetAttribute('setVersion')
        setVersion = $node.GetAttribute('setVersion')
        warnBelowVersion = $(if ($node.HasAttribute('warnBelowVersion')) { $node.GetAttribute('warnBelowVersion') })
    }
}

function Get-CodeUnits([string] $Text) {
    ($Text.ToCharArray() | ForEach-Object { '{0:X4}' -f [int]$_ }) -join ' '
}

function Write-Oracle([int] $Version) {
    $file = "unicode-formulas-compat-v$Version.xlsx"
    $path = Join-Path $output $file
    $observed = [ordered]@{}
    $book = $excel.Workbooks.Add(-4167)
    try {
        $property = $book | Get-Member -Name CompatibilityVersion
        $book.CompatibilityVersion = $Version
        $comVersion = $book.CompatibilityVersion
        Assert-Equal $comVersion $Version 'Excel COM compatibility version'
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Unicode Formulas'
        $sheet.Range('D1').Value2 = $emoji
        $sheet.Range('D2').Value2 = "A$($emoji)B"
        $sheet.Range('D3').Value2 = $heart
        $sheet.Range('D4').Value2 = "A$($heart)B"
        $sheet.Range('D6').Formula2 = '=NA()'
        $sheet.Range('D7').Value2 = "B$($emoji)A"
        $sheet.Range('D8').Value2 = 'BA'
        $sheet.Range('D9').Value2 = $selector
        $sheet.Range('D10').Value2 = $supplementarySelector
        $sheet.Range('D11').Value2 = "A$heartBase$($supplementarySelector)B"
        $row = 0
        foreach ($case in $cases.GetEnumerator()) {
            $row++
            if ($null -eq $case.Value) { continue } # Space for the range spill.
            $sheet.Range("A$row").Value2 = [string]$case.Key
            $sheet.Range("B$row").Formula2 = '=' + $case.Value
        }
        $excel.CalculateFullRebuild()
        Assert-Equal $excel.CalculationState 0 'Excel calculation state'
        $row = 0
        foreach ($case in $cases.GetEnumerator()) {
            $row++
            if ($null -eq $case.Value) { continue }
            $range = $sheet.Range("B$row")
            if ($range.HasSpill) { $range = $range.SpillingToRange }
            foreach ($cell in $range.Cells) {
                $address = $cell.Address($false, $false)
                $value = $cell.Value2
                $formula2 = if ($cell.HasFormula) { $cell.Formula2 } else { '' }
                if ($value -is [string]) {
                    $observed[$address] = @($case.Key, $formula2, 'str', (Get-CodeUnits $value))
                } elseif ($value -is [int] -and $value -lt 0 -and $errorValues.ContainsKey($value -band 65535)) {
                    $observed[$address] = @($case.Key, $formula2, 'e', $errorValues[$value -band 65535])
                } else {
                    $observed[$address] = @($case.Key, $formula2, 'n', [double]$value)
                }
            }
        }
        $book.SaveAs($path, 51)
    } finally { $book.Close($false) }

    $records = [Collections.Generic.List[object]]::new()
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $compatibility = Get-Compatibility (Read-Part $zip 'xl/workbook.xml')
        Assert-Equal $compatibility.effectiveVersion $Version 'Saved workbook compatibility version'
        $xml = Read-Part $zip 'xl/worksheets/sheet1.xml'
        foreach ($cell in $xml.worksheet.sheetData.row.c) {
            $address = $cell.GetAttribute('r')
            if (-not $observed.Contains($address)) { continue }
            $label, $formula2, $type, $value = $observed[$address]
            $ns = $cell.NamespaceURI
            $f = $cell.GetElementsByTagName('f', $ns).Item(0)
            $formula = ''
            $spillRef = ''
            if ($null -ne $f) { $formula = $f.InnerText; $spillRef = $f.GetAttribute('ref') }
            Assert-Equal ($formula -creplace '_xlfn\.', '') ($formula2 -creplace '^=', '') "$file $address formula"
            $node = $cell.GetElementsByTagName('v', $ns).Item(0)
            if ($null -eq $node) { throw "$file $address has no native cache." }
            $cache = $node.InnerText
            $kind = $cell.GetAttribute('t')
            if (!$kind) { $kind = 'n' }
            Assert-Equal $kind $type "$file $address cache type"
            $units = $null
            if ($kind -eq 'str') {
                $decoded = [regex]::Replace($cache, '_x([0-9a-fA-F]{4})_', {
                    param($match)
                    [string][char][Convert]::ToInt32($match.Groups[1].Value, 16)
                })
                $units = Get-CodeUnits $decoded
                Assert-Equal $units $value "$file $address UTF-16 cache"
            } elseif ($kind -eq 'n') {
                Assert-Equal ([double]::Parse($cache, [Globalization.CultureInfo]::InvariantCulture)) $value "$file $address numeric cache"
            } else {
                Assert-Equal $cache $value "$file $address error cache"
            }
            $records.Add(@($address, $label, $formula, $spillRef, $kind, $cache, $units))
        }
        Assert-Equal $records.Count $observed.Count "$file result count"
        $expectedLength = if ($Version -eq 1) { '2' } else { '1' }
        Assert-Equal $records[0][2] 'LEN(D1)' "$file mode control formula"
        Assert-Equal $records[0][4] 'n' "$file mode control type"
        Assert-Equal $records[0][5] $expectedLength "$file emoji LEN mode control"
        $spill = @($records | Where-Object { $_[1] -eq 'REPLACE range spill' })
        Assert-Equal $spill.Count 2 "$file REPLACE spill result count"
        Assert-Equal $spill[0][3] ($spill[0][0] + ':' + $spill[1][0]) "$file REPLACE spill range"
    } finally { $zip.Dispose() }

    $metadata = $producer + [ordered]@{
        file = $file
        sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
        compatibility = $compatibility
        compatibilityComProperty = $property.Definition.Trim()
        compatibilityComValue = $comVersion
        cacheCount = $records.Count
        columns = @('cell','case','xmlFormula','spillRef','cacheType','xmlValue','decodedUtf16CodeUnits')
    }
    $lines = @(
        ConvertTo-Json -InputObject $metadata -Depth 6 -Compress
        foreach ($record in $records) { ConvertTo-Json -InputObject $record -Compress }
    )
    [IO.File]::WriteAllLines((Join-Path $output "unicode-formulas-compat-v$Version.provenance.jsonl"), [string[]]$lines)
}

$emoji = [char]::ConvertFromUtf32(0x1F600)
$heartBase = [string][char]0x2764
$selector = [string][char]0xFE0F
$supplementarySelector = [char]::ConvertFromUtf32(0xE0100)
$heart = $heartBase + $selector
$cases = [ordered]@{
    'LEN emoji mode control' = 'LEN(D1)'
    'LEN emoji between ASCII' = 'LEN(D2)'
    'LEN reversed control' = 'LEN(D7)'
    'LEN ASCII control' = 'LEN(D8)'
    'LEN heart with VS16' = 'LEN(D3)'
    'LEN heart with VS16 between ASCII' = 'LEN(D4)'
    'LEN supplementary selector' = 'LEN(D10)'
    'LEN supplementary selector between ASCII' = 'LEN(D11)'
    'MID first emoji position' = 'MID(D2,2,1)'
    'MID second position after A' = 'MID(D2,3,1)'
    'MID two characters after A' = 'MID(D2,2,2)'
    'MID reversed tail control' = 'MID(D7,3,1)'
    'MID ASCII tail control' = 'MID(D8,2,1)'
    'MID selects VS16' = 'MID(D4,3,1)'
    'MID after VS16' = 'MID(D4,4,1)'
    'MID after supplementary selector' = 'MID(D11,4,1)'
    'FIND after emoji' = 'FIND("B",D2)'
    'FIND emoji' = 'FIND(D1,D2)'
    'FIND after emoji from position 4' = 'FIND("B",D2,4)'
    'FIND reversed tail control' = 'FIND("A",D7)'
    'FIND ASCII control' = 'FIND("A",D8)'
    'FIND VS16' = 'FIND(D9,D4)'
    'FIND after VS16' = 'FIND("B",D4)'
    'FIND after supplementary selector' = 'FIND("B",D11)'
    'SEARCH after emoji' = 'SEARCH("b",D2)'
    'SEARCH wildcard matching emoji then B' = 'SEARCH("?b",D2)'
    'SEARCH two wildcard characters before B' = 'SEARCH("??b",D2)'
    'SEARCH any-length wildcard before B' = 'SEARCH("*b",D2)'
    'SEARCH emoji literal' = 'SEARCH(D1,D2)'
    'SEARCH after emoji from position 4' = 'SEARCH("b",D2,4)'
    'SEARCH reversed tail control' = 'SEARCH("a",D7)'
    'SEARCH ASCII control' = 'SEARCH("a",D8)'
    'SEARCH VS16' = 'SEARCH(D9,D4)'
    'SEARCH after VS16' = 'SEARCH("b",D4)'
    'SEARCH after supplementary selector' = 'SEARCH("b",D11)'
    'REPLACE first emoji position' = 'REPLACE(D2,2,1,"X")'
    'REPLACE two positions after A' = 'REPLACE(D2,2,2,"X")'
    'REPLACE position after emoji in version 2' = 'REPLACE(D2,3,1,"X")'
    'REPLACE reversed tail control' = 'REPLACE(D7,3,1,"X")'
    'REPLACE ASCII control' = 'REPLACE(D8,2,1,"X")'
    'REPLACE VS16 only' = 'REPLACE(D4,3,1,"X")'
    'REPLACE after VS16' = 'REPLACE(D4,4,1,"X")'
    'REPLACE after supplementary selector' = 'REPLACE(D11,4,1,"X")'
    'REPLACE decimal numeric text arguments' = 'REPLACE("ABCDE","2.9","1.9","X")'
    'REPLACE Boolean positions and replacement' = 'REPLACE("ABCDE",TRUE,TRUE,FALSE)'
    'REPLACE numeric source and replacement' = 'REPLACE(12345,2,2,99)'
    'REPLACE blank replacement' = 'REPLACE("ABCDE",2,2,D5)'
    'REPLACE blank source' = 'REPLACE(D5,1,1,"X")'
    'REPLACE blank start' = 'REPLACE("ABCDE",D5,2,"X")'
    'REPLACE blank count' = 'REPLACE("ABCDE",2,D5,"X")'
    'REPLACE empty result' = 'REPLACE("A",1,1,"")'
    'REPLACE zero start' = 'REPLACE("ABCDE",0,1,"X")'
    'REPLACE negative count' = 'REPLACE("ABCDE",1,-1,"X")'
    'REPLACE start beyond string appends' = 'REPLACE("ABCDE",99,2,"X")'
    'REPLACE count beyond string clamps' = 'REPLACE("ABCDE",2,99,"X")'
    'REPLACE start at int32 max' = 'REPLACE("ABCDE",2147483647,1,"X")'
    'REPLACE start beyond int32 max' = 'REPLACE("ABCDE",2147483648,1,"X")'
    'REPLACE huge start' = 'REPLACE("ABCDE",1E100,1,"X")'
    'REPLACE huge count' = 'REPLACE("ABCDE",2,1E100,"X")'
    'REPLACE output above 32767 characters' = 'REPLACE(REPT("a",32767),1,0,"X")'
    'REPLACE source NA then bad start' = 'REPLACE(D6,"bad",1,"X")'
    'REPLACE bad start then replacement NA' = 'REPLACE("ABC","bad",1,D6)'
    'REPLACE source NA then count division error' = 'REPLACE(D6,2,1/0,"X")'
    'REPLACE count division error then replacement NA' = 'REPLACE("ABC",2,1/0,D6)'
    'REPLACE range spill' = 'REPLACE(D2:D3,2,1,"X")'
    'REPLACE spill space' = $null
}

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
    $excel.AutomationSecurity = 3
    $producer = [ordered]@{
        producer = 'Microsoft Excel for Windows desktop'
        version = [string]$excel.Version
        build = [string]$excel.Build
        fileVersion = (Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        generatedUtc = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
        generator = 'Build/Verification/New-ExcelUnicodeCompatibilityOracles.ps1'
        compatibilityDocumentation = 'https://support.microsoft.com/en-us/excel/compatibility-versions'
        versionXmlDocumentation = 'https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/294f537a-8085-415a-82ad-979e2912c316'
    }
    Write-Oracle 1
    Write-Oracle 2
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
