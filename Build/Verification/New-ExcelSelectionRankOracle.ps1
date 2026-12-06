#Requires -Version 7.0
<#
.SYNOPSIS
Creates two original Windows desktop Excel formula oracles.
.DESCRIPTION
Run on Windows with desktop Excel. Supply a new or empty output directory.
Writes the two native XLSX files and sends provenance and verified caches as JSON
to stdout. The XLSX packages are read without modification after Excel closes.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Windows desktop Excel is required.' }

$directory = [IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($directory)
$paths = @(
    (Join-Path $directory 'ExcelSelection-f542.xlsx')
    (Join-Path $directory 'ExcelPercentRank-f542.xlsx')
)
foreach ($path in $paths) {
    if (Test-Path -LiteralPath $path) { throw "Output already exists: $path" }
}

function Set-Cell($Sheet, [string] $Address, $Value, [switch] $Formula) {
    $cell = $Sheet.Range($Address)
    try {
        if ($Formula) { $cell.Formula2 = [string]$Value }
        elseif ($Value -is [double]) { $cell.Value2 = [double]$Value }
        else { $cell.Value2 = [string]$Value }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
}

function Read-ComCell($Sheet, [string] $Address) {
    $cell = $Sheet.Range($Address)
    try {
        $raw = $cell.Value2
        # The COM binder returns Excel VT_ERROR as a signed Int32 HRESULT.
        $kind = switch ($raw) {
            { $null -eq $_ } { 'blank'; break }
            { $_ -is [int] } { 'error'; break }
            { $_ -is [bool] } { 'boolean'; break }
            { $_ -is [double] } { 'number'; break }
            { $_ -is [string] } { 'text'; break }
            default { throw "Unexpected COM cell type at $Address" }
        }
        [pscustomobject]@{
            Kind = $kind
            Value = if ($kind -eq 'error') { $cell.Text } else { $raw }
            ErrorHResult = if ($kind -eq 'error') { $raw }
            HasSpill = $cell.HasSpill -eq $true
        }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
}

function Write-Selection($Book, $Sheet, $Provenance) {
    Set-Cell $Sheet A1 'Function and selector'
    Set-Cell $Sheet B1 'Native output starts in C'
    Set-Cell $Sheet K1 'Source K2:N5'
    $source = @(
        @([double]11, 'north', '=TRUE()', [double]14),
        @([double]21, 'south', '=FALSE()', [double]24),
        @([double]31, 'east', '=TRUE()', [double]34),
        @([double]41, 'west', '=FALSE()', [double]44)
    )
    for ($row = 0; $row -lt $source.Count; $row++) {
        for ($col = 0; $col -lt 4; $col++) {
            $value = $source[$row][$col]
            Set-Cell $Sheet ('{0}{1}' -f [char](75 + $col), (2 + $row)) $value -Formula:("$value".StartsWith('='))
        }
    }

    $names = $Book.Names
    try {
        $name = $names.Add('NumericIndices', '=1')
        try {
            $name.RefersToLocal = '={2' + $Provenance.ArrayColumnSeparator + '1}'
            if ($name.RefersTo -cne '={2,1}') { throw "Incorrect horizontal name: $($name.RefersTo)" }
        } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($name) }

        $name = $names.Add('VerticalIndices', '=1')
        try {
            $name.RefersToLocal = '={2' + $Provenance.ArrayRowSeparator + '1}'
            if ($name.RefersTo -cne '={2;1}') { throw "Incorrect vertical name: $($name.RefersTo)" }
        } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($name) }

        foreach ($definition in $script:literalNames.GetEnumerator()) {
            if ($definition.Key -in 'NumericIndices', 'VerticalIndices') { continue }
            $name = $names.Add($definition.Key, ('=' + $definition.Value))
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($name)
        }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($names) }

    $selectors = [ordered]@{
        'Named horizontal numeric literal' = 'NumericIndices'
        'Named vertical numeric literal' = 'VerticalIndices'
        'Named horizontal numeric text' = 'TextIndices'
        'Named vertical numeric text' = 'VerticalTextIndices'
        'Named horizontal Boolean' = 'BooleanIndices'
        'Named vertical Boolean' = 'VerticalBooleanIndices'
        'Computed numeric selector' = 'SEQUENCE(1,2,4,-3)'
        'Inline numeric literal control' = '{2,1}'
        'Select mixed output types' = '3,2'
        'Scalar TRUE literal' = 'TRUE'
        'Scalar FALSE literal' = 'FALSE'
        'Scalar TRUE expression' = 'TRUE()'
        'Zero index' = '0'
        'Out-of-range index' = '5'
        'Non-numeric text index' = '"bad"'
        'Zero then out of range' = '0,5'
        'Zero then NA' = '0,NA()'
        'NA then zero' = 'NA(),0'
        'Out of range then divide by zero' = '5,1/0'
        'NA then divide by zero with zero index' = '0,NA(),1/0'
        'Divide by zero then NA with zero index' = '0,1/0,NA()'
        'Non-numeric text then NA' = '"bad",NA()'
        'NA then non-numeric text' = 'NA(),"bad"'
    }
    $row = 2
    foreach ($function in 'CHOOSECOLS', 'CHOOSEROWS') {
        foreach ($selector in $selectors.GetEnumerator()) {
            $label = "$function / $($selector.Key)"
            $formula = '={0}($K$2:$N$5,{1})' -f $function, $selector.Value
            Set-Cell $Sheet "A$row" $label
            Set-Cell $Sheet "C$row" $formula -Formula
            [pscustomobject]@{
                Label = $label
                Address = "C$row"
                Formula = $formula
                Window = @(
                    foreach ($r in $row..($row + 3)) {
                        foreach ($col in 'C', 'D', 'E', 'F') { "$col$r" }
                    }
                )
            }
            $row += 4
        }
    }
}

function Write-Rank($Sheet) {
    $headers = [ordered]@{
        A1 = 'Input and query'
        B1 = 'Explicit significance'
        C1 = 'PERCENTRANK query'
        D1 = 'PERCENTRANK.INC query'
        E1 = 'PERCENTRANK at 0'
        F1 = 'PERCENTRANK.INC at 0'
        G1 = 'PERCENTRANK at 100'
        H1 = 'PERCENTRANK.INC at 100'
        K1 = 'Blank range'
        L1 = 'All-text range'
        M1 = 'Singleton'
        N1 = 'Numeric range'
        L2 = 'alpha'
        L3 = 'beta'
        L4 = 'gamma'
        M2 = [double]7
        N2 = [double]0
        N3 = [double]100
    }
    foreach ($entry in $headers.GetEnumerator()) { Set-Cell $Sheet $entry.Key $entry.Value }

    $row = 2
    $controls = @(
        @{ Label = 'Blank range, query 29'; Range = '$K$2:$K$4'; Query = 29 }
        @{ Label = 'All text, query 29'; Range = '$L$2:$L$4'; Query = 29 }
        @{ Label = 'Singleton, exact match'; Range = '$M$2:$M$2'; Query = 7 }
        @{ Label = 'Singleton, below'; Range = '$M$2:$M$2'; Query = 6 }
        @{ Label = 'Singleton, above'; Range = '$M$2:$M$2'; Query = 8 }
    )
    foreach ($control in $controls) {
        Set-Cell $Sheet "A$row" $control.Label
        foreach ($target in @(@('C', 'PERCENTRANK'), @('D', 'PERCENTRANK.INC'))) {
            $address = $target[0] + $row
            $formula = '={0}({1},{2})' -f $target[1], $control.Range, $control.Query
            Set-Cell $Sheet $address $formula -Formula
            [pscustomobject]@{ Label = $control.Label; Address = $address; Formula = $formula; Window = @($address) }
        }
        $row++
    }

    $targets = [ordered]@{
        C = @('PERCENTRANK', 29)
        D = @('PERCENTRANK.INC', 29)
        E = @('PERCENTRANK', 0)
        F = @('PERCENTRANK.INC', 0)
        G = @('PERCENTRANK', 100)
        H = @('PERCENTRANK.INC', 100)
    }
    foreach ($significance in 'default', '0.9', '1', '2', '15', '307.9', '308', '308.9', '309', '310', '1E100') {
        Set-Cell $Sheet "A$row" "Numeric range, significance $significance"
        $argument = ''
        if ($significance -ne 'default') {
            Set-Cell $Sheet "B$row" ([double]::Parse($significance, [Globalization.CultureInfo]::InvariantCulture))
            $argument = ",`$B`$$row"
        }
        foreach ($target in $targets.GetEnumerator()) {
            $address = $target.Key + $row
            $formula = '={0}($N$2:$N$3,{1}{2})' -f $target.Value[0], $target.Value[1], $argument
            Set-Cell $Sheet $address $formula -Formula
            [pscustomobject]@{
                Label = "$($target.Value[0]), query $($target.Value[1]), significance $significance"
                Address = $address
                Formula = $formula
                Window = @($address)
            }
        }
        $row++
    }
}

function Read-Part($Zip, [string] $Part) {
    $entry = $Zip.GetEntry($Part)
    if ($null -eq $entry) { throw "Missing XLSX part: $Part" }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Cache($Cell, $Strings) {
    $raw = if ($null -ne $Cell) { $Cell.GetElementsByTagName('v').Item(0) }
    if ($null -eq $raw) {
        return [pscustomobject]@{ Kind = 'blank'; Value = $null; Raw = $null }
    }
    $value = $raw.InnerText
    $kind = switch ($Cell.GetAttribute('t')) {
        'e' { 'error' }
        'b' { 'boolean' }
        's' { 'text' }
        'str' { 'text' }
        'n' { 'number' }
        ''  { 'number' }
        default { throw "Unexpected cache type at $($Cell.GetAttribute('r'))" }
    }
    $typed = switch ($Cell.GetAttribute('t')) {
        'b' { $value -eq '1' }
        's' { $Strings[[int]$value] }
        default {
            if ($kind -eq 'number') { [double]::Parse($value, [Globalization.CultureInfo]::InvariantCulture) }
            else { $value }
        }
    }
    [pscustomobject]@{ Kind = $kind; Value = $typed; Raw = $value }
}

function Assert-Cache($Com, $Cache, [string] $Address) {
    if ($Com.Kind -ne $Cache.Kind) { throw "COM and XLSX cache type differ at $Address" }
    if ($Com.Value -cne $Cache.Value) {
        throw "COM and XLSX cache value differ at ${Address}: $($Com.Value) / $($Cache.Value)"
    }
}

function Get-Rectangle([string] $Reference) {
    # All tested output columns are single letters. Fail if the layout expands.
    if ($Reference -cnotmatch '^([A-Z])([0-9]+)(?::([A-Z])([0-9]+))?$') {
        throw "Unexpected formula range: $Reference"
    }
    $startColumn = [int][char]$Matches[1]
    $startRow = [int]$Matches[2]
    $endColumn = if ($Matches.ContainsKey(3)) { [int][char]$Matches[3] } else { $startColumn }
    $endRow = if ($Matches.ContainsKey(4)) { [int]$Matches[4] } else { $startRow }
    foreach ($row in $startRow..$endRow) {
        foreach ($column in $startColumn..$endColumn) {
            '{0}{1}' -f [char]$column, $row
        }
    }
}

function Read-SavedEvidence([string] $Path, $Cases, $Snapshot, [bool] $Selection) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $sheet = Read-Part $zip 'xl/worksheets/sheet1.xml'
        $strings = @(
            if ($null -ne $zip.GetEntry('xl/sharedStrings.xml')) {
                $part = Read-Part $zip 'xl/sharedStrings.xml'
                foreach ($entry in $part.GetElementsByTagName('si')) { $entry.InnerText }
            }
        )
        $cells = @{}
        foreach ($cell in $sheet.GetElementsByTagName('c')) { $cells[$cell.GetAttribute('r')] = $cell }
        $savedNames = [ordered]@{}
        if ($Selection) {
            foreach ($name in $workbook.GetElementsByTagName('definedName')) {
                if ($name.HasAttribute('localSheetId')) { throw 'Expected a workbook-scoped name.' }
                $savedNames[$name.GetAttribute('name')] = $name.InnerText
            }
            foreach ($expected in $script:literalNames.GetEnumerator()) {
                if ($savedNames[$expected.Key] -cne $expected.Value) {
                    throw "Unexpected saved definedName for $($expected.Key): $($savedNames[$expected.Key])"
                }
            }
            $indices = $savedNames.NumericIndices.Trim('{}').Split(',')
            if ($indices.Count -ne 2 -or $indices[0] -cne '2' -or $indices[1] -cne '1') {
                throw 'Expected two horizontal numeric elements in the saved NumericIndices name.'
            }
        }
        $verifiedCases = @(
            foreach ($case in $Cases) {
                $anchor = $cells[$case.Address]
                $formula = if ($null -ne $anchor) { $anchor.GetElementsByTagName('f').Item(0) }
                if ($null -eq $formula) { throw "Missing saved formula at $($case.Address)" }
                $normalizedFormula = '=' + ($formula.InnerText -creplace '_xlfn\.|_xlws\.', '')
                if ($normalizedFormula -cne $case.Formula) {
                    throw "Saved formula differs from Formula2 at $($case.Address): $normalizedFormula"
                }
                $reference = $formula.GetAttribute('ref')
                if (-not $reference) { $reference = $case.Address }
                $rectangle = @(Get-Rectangle $reference)
                if ($rectangle[0] -ne $case.Address) { throw "Incorrect saved anchor in $reference" }
                foreach ($address in $rectangle) {
                    if ($address -notin $case.Window) { throw "Unexpected saved output range: $reference" }
                }
                $values = @(
                    foreach ($address in $case.Window) {
                        $com = $Snapshot[$address]
                        $cache = Read-Cache $cells[$address] $strings
                        Assert-Cache $com $cache $address
                        if ($com.HasSpill -ne ($rectangle.Count -gt 1 -and $address -in $rectangle)) {
                            throw "COM spill membership disagrees with saved shape at $address"
                        }
                        if ($address -in $rectangle) {
                            if ($cache.Kind -eq 'blank') { throw "Missing output cache at $address" }
                            [pscustomobject]@{
                                Address = $address
                                Kind = $cache.Kind
                                SavedValue = $cache.Value
                                RawCache = $cache.Raw
                                ComValue = $com.Value
                                ErrorHResult = $com.ErrorHResult
                            }
                        } elseif ($cache.Kind -ne 'blank') { throw "Output lies outside saved shape at $address" }
                    }
                )
                [pscustomobject]@{
                    Case = $case.Label
                    SavedFormula = $formula.InnerText
                    SavedRange = $reference
                    Values = $values
                }
            }
        )
        if ($Selection) {
            if ($verifiedCases[0].SavedRange -ne 'C2:D5' -or
                $verifiedCases[0].Values[0].SavedValue -cne 'north' -or
                $verifiedCases[0].Values[1].SavedValue -ne 11) {
                throw 'NumericIndices did not select both columns in 2,1 order.'
            }
        }
        foreach ($address in $Snapshot.Keys) {
            if ($address[0] -in 'C', 'D', 'E', 'F', 'G', 'H') { continue }
            Assert-Cache $Snapshot[$address] (Read-Cache $cells[$address] $strings) $address
        }
        [ordered]@{
            File = [IO.Path]::GetFileName($Path)
            SHA256 = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
            WorkbookNames = $savedNames
            Cases = $verifiedCases
        }
    } finally { $zip.Dispose() }
}

$script:literalNames = [ordered]@{
    NumericIndices = '{2,1}'
    VerticalIndices = '{2;1}'
    TextIndices = '{"2","1"}'
    VerticalTextIndices = '{"2";"1"}'
    BooleanIndices = '{TRUE,FALSE}'
    VerticalBooleanIndices = '{TRUE;FALSE}'
}

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ExcelOracleWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
"@

$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$application = $null
$bookCollection = $null
$owned = $false
$runs = @()
try {
    $application = New-Object -ComObject Excel.Application
    [uint32]$excelProcessId = 0
    [void][ExcelOracleWindow]::GetWindowThreadProcessId([IntPtr]$application.Hwnd, [ref]$excelProcessId)
    if ($excelProcessId -eq 0 -or $excelProcessId -in $existing) {
        throw 'Excel COM did not start a verifiable owned process.'
    }
    $owned = $true
    $application.Visible = $false
    $application.DisplayAlerts = $false
    $application.AutomationSecurity = 3

    $exe = (Get-Process -Id $excelProcessId).Path
    $signature = Get-AuthenticodeSignature -LiteralPath $exe
    $provenance = [ordered]@{
        Producer = 'Microsoft Excel desktop for Windows'
        Version = [string]$application.Version
        Build = [string]$application.Build
        ExecutableVersion = (Get-Item -LiteralPath $exe).VersionInfo.FileVersion
        ExecutableSHA256 = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash.ToLowerInvariant()
        AuthenticodeStatus = [string]$signature.Status
        Signer = $signature.SignerCertificate.Subject
        SignerThumbprint = $signature.SignerCertificate.Thumbprint
        DecimalSeparator = $application.International(3)
        ListSeparator = $application.International(5)
        ArrayColumnSeparator = $application.International(14)
        ArrayRowSeparator = $application.International(15)
        GeneratedUtc = [DateTime]::UtcNow.ToString('o')
        GeneratorSHA256 = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
        Calculation = 'COM Formula2, CalculateFullRebuild, XLSX SaveAs (51)'
    }
    $bookCollection = $application.Workbooks
    foreach ($index in 0..1) {
        $book = $bookCollection.Add(-4167)
        $sheets = $null
        $sheet = $null
        try {
            $application.Calculation = -4105
            $sheets = $book.Worksheets
            $sheet = $sheets.Item(1)
            $selection = $index -eq 0
            $sheet.Name = if ($selection) { 'Selection' } else { 'PercentRank' }
            $cases = if ($selection) { @(Write-Selection $book $sheet $provenance) } else { @(Write-Rank $sheet) }
            $row = 1
            foreach ($field in $provenance.GetEnumerator()) {
                Set-Cell $sheet "Q$row" $field.Key
                Set-Cell $sheet "R$row" ("'" + $field.Value) -Formula
                $row++
            }
            foreach ($column in @('A:A', 'B:B', 'C:H', 'K:N', 'Q:Q', 'R:R')) {
                $range = $sheet.Range($column)
                try {
                    $range.ColumnWidth = switch ($column) {
                        'A:A' { if ($selection) { 63 } else { 39 } }
                        'B:B' { 25 }
                        'C:H' { if ($selection) { 15 } else { 24 } }
                        'K:N' { 17 }
                        'Q:Q' { 26 }
                        'R:R' { 80 }
                    }
                } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
            $application.CalculateFullRebuild()
            if ($application.CalculationState -ne 0) { throw 'Excel has pending calculations.' }
            $snapshot = @{}
            foreach ($case in $cases) {
                foreach ($address in $case.Window) { $snapshot[$address] = Read-ComCell $sheet $address }
            }
            $inputAddresses = if ($selection) {
                foreach ($row in 2..5) { foreach ($col in 'K', 'L', 'M', 'N') { "$col$row" } }
            } else {
                'K2', 'K3', 'K4', 'L2', 'L3', 'L4', 'M2', 'N2', 'N3'
                foreach ($row in 8..17) { "B$row" }
            }
            foreach ($address in $inputAddresses) { $snapshot[$address] = Read-ComCell $sheet $address }
            $book.SaveAs($paths[$index], 51)
            $runs += @{ Path = $paths[$index]; Cases = $cases; Snapshot = $snapshot; Selection = $selection }
        } finally {
            try { $book.Close($false) } finally {
                foreach ($object in @($sheet, $sheets, $book)) {
                    if ($null -ne $object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
                }
            }
        }
    }
} finally {
    try {
        if ($owned) { $application.Quit() }
    } finally {
        foreach ($object in @($bookCollection, $application)) {
            if ($null -ne $object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
        }
        if ($owned) {
            $process = Get-Process -Id $excelProcessId -ErrorAction SilentlyContinue
            if ($null -ne $process -and -not $process.WaitForExit(5000)) {
                throw "Owned Excel process $excelProcessId did not exit after Quit."
            }
        }
    }
}

[ordered]@{
    Provenance = $provenance
    Workbooks = @(
        foreach ($run in $runs) { Read-SavedEvidence $run.Path $run.Cases $run.Snapshot $run.Selection }
    )
} | ConvertTo-Json -Depth 10
