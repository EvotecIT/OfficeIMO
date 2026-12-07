<#
.SYNOPSIS
Creates native desktop Excel oracles for 3D references and common functions.
.DESCRIPTION
Run in Windows PowerShell with Excel closed and supply a new disposable output directory.
.EXAMPLE
powershell -NoProfile -File Build/Verification/New-ExcelCommonAnd3DOracles.ps1 -OutputDirectory D:\Scratch\ExcelOracles
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression

$errors = @{
    2000 = '#NULL!'; 2007 = '#DIV/0!'; 2015 = '#VALUE!'; 2023 = '#REF!'
    2029 = '#NAME?'; 2036 = '#NUM!'; 2042 = '#N/A'; 2043 = '#GETTING_DATA'
}
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Assert-Equal($Actual, $Expected, [string] $Context) {
    if ($Actual -cne $Expected) {
        throw "$Context expected '$Expected', got '$Actual'."
    }
}

function Read-Part($Zip, [string] $Part) {
    $reader = [IO.StreamReader]::new($Zip.GetEntry($Part).Open())
    try {
        $xml = [xml]::new()
        $xml.PreserveWhitespace = $true
        $xml.Load($reader)
        $xml
    } finally { $reader.Dispose() }
}

function Decode-ExcelText([string] $Value) {
    [regex]::Replace($Value, '_x([0-9a-fA-F]{4})_', {
        param($match)
        [string][char][Convert]::ToInt32($match.Groups[1].Value, 16)
    })
}

function Write-Cases($Sheet, $Cases) {
    $row = 0
    foreach ($case in $Cases.GetEnumerator()) {
        $row++
        if ($null -eq $case.Value) { continue }
        $Sheet.Range("A$row").Value2 = [string] $case.Key
        $Sheet.Range("B$row").Formula2 = '=' + $case.Value
    }
}

function Save-Oracle($Book, $Cases, [string] $File, [hashtable] $Checks) {
    $excel.CalculateFullRebuild()
    Assert-Equal $excel.CalculationState 0 'Excel calculation state'
    $resultSheet = $Book.Worksheets.Item(1)
    $observed = [ordered]@{}
    $row = 0
    foreach ($case in $Cases.GetEnumerator()) {
        $row++
        if ($null -eq $case.Value) { continue }
        $bounds = $resultSheet.Range("B$row")
        if ($bounds.HasSpill) { $bounds = $bounds.SpillingToRange }
        foreach ($cell in $bounds.Cells) {
            $address = $cell.Address($false, $false)
            $value = $cell.Value2
            $type = 'n'
            if ($value -is [string]) { $type = 'str' }
            elseif ($value -is [bool]) { $type = 'b'; $value = [int] $value }
            elseif ($value -is [int] -and $value -lt 0 -and $errors.ContainsKey($value -band 65535)) {
                $type = 'e'
                $value = $errors[$value -band 65535]
            }
            $formula = ''
            if ($cell.HasFormula) { $formula = $cell.Formula2 }
            $observed[$address] = @($case.Key, $case.Value, $formula, $type, $value)
        }
    }

    $path = Join-Path $output "$File.xlsx"
    $comNames = @{}
    foreach ($name in $Book.Names) {
        if ($name.Name -notlike '_xlfn.*') { $comNames[$name.Name] = $name.RefersTo }
    }
    $Book.SaveAs($path, 51)
    $stream = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    $zip = $null
    try {
        $sha256 = (Get-FileHash -InputStream $stream -Algorithm SHA256).Hash.ToLowerInvariant()
        $stream.Position = 0
        $zip = [IO.Compression.ZipArchive]::new($stream, 'Read')
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $sheetEntries = @($workbook.workbook.sheets.sheet)
        $sheetNames = @($sheetEntries | ForEach-Object { $_.GetAttribute('name') })
        $hidden = @($sheetEntries | Where-Object { $_.GetAttribute('state') -eq 'hidden' } |
            ForEach-Object { $_.GetAttribute('name') })
        $rid = $sheetEntries[0].GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $part = 'xl/' + ($rels.Relationships.Relationship | Where-Object Id -CEQ $rid).Target
        $worksheet = Read-Part $zip $part
        $names = [ordered]@{}
        foreach ($name in $workbook.GetElementsByTagName('definedName', $workbook.DocumentElement.NamespaceURI)) {
            $key = $name.GetAttribute('name')
            $names[$key] = $name.InnerText
            Assert-Equal ("=" + $name.InnerText) $comNames[$key] "$File $key defined-name formula"
        }
        Assert-Equal $names.Count $comNames.Count "$File persisted defined-name count"

        $records = [Collections.Generic.List[object]]::new()
        foreach ($xmlCell in $worksheet.worksheet.sheetData.row.c) {
            $address = $xmlCell.GetAttribute('r')
            if (-not $observed.Contains($address)) { continue }
            $label, $inputFormula, $formula2, $type, $value = $observed[$address]
            $ns = $xmlCell.NamespaceURI
            $formula = $xmlCell.GetElementsByTagName('f', $ns).Item(0)
            $rawFormula = ''
            $spillRef = ''
            if ($null -ne $formula) {
                $rawFormula = $formula.InnerText
                $spillRef = $formula.GetAttribute('ref')
            }
            Assert-Equal ($rawFormula -creplace '_xlfn\.', '') ($formula2 -creplace '^=', '') "$File $address formula"
            $rawValue = $xmlCell.GetElementsByTagName('v', $ns).Item(0)
            if ($null -eq $rawValue) { throw "$File $address is missing its Excel cache." }
            $cache = $rawValue.InnerText
            $xmlType = $xmlCell.GetAttribute('t')
            $kind = if ($xmlType) { $xmlType } else { 'n' }
            Assert-Equal $kind $type "$File $address ($label) cache kind"
            if ($kind -eq 'n') {
                $number = [double]::Parse($cache, $invariant)
                $tolerance = [Math]::Abs([double]$value) * 4E-15
                if ([Math]::Abs($number - [double]$value) -gt $tolerance) {
                    throw "$File $address ($label) COM value $value differs from XML value $cache."
                }
            } elseif ($kind -eq 'str') {
                Assert-Equal (Decode-ExcelText $cache) $value "$File $address ($label) text cache"
            } else {
                Assert-Equal $cache ([string] $value) "$File $address ($label) cache"
            }
            $records.Add(@($address, $label, $inputFormula, $formula2, $rawFormula, $spillRef, $kind, $cache))
            if ($Checks.ContainsKey($address)) {
                Assert-Equal "$kind $cache" $Checks[$address] "$File $address control cache"
            }
            if ($Checks.ContainsKey($label)) {
                Assert-Equal "$kind $cache" $Checks[$label] "$File $label control cache"
            }
        }
        Assert-Equal $records.Count $observed.Count "$File persisted result count"
        if ($Checks.ContainsKey('sheetOrder')) {
            Assert-Equal ($sheetNames -join '|') $Checks.sheetOrder "$File sheet order"
            Assert-Equal ($hidden -join '|') 'March' "$File hidden sheets"
            Assert-Equal $names.AcrossMonths $Checks.name "$File AcrossMonths"
            Assert-Equal $records[3][4] $Checks.direct "$File rewritten direct SUM"
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        $stream.Dispose()
    }

    $header = $producer + [ordered]@{
        file = "$File.xlsx"
        sha256 = $sha256
        sheets = $sheetNames
        hiddenSheets = $hidden
        definedNames = $names
        cachedCellCount = $records.Count
        resultColumns = @('cell', 'case', 'inputFormula', 'savedFormula2', 'xmlFormula', 'spillRef', 'cacheType', 'xmlValue')
    }
    # The first line holds workbook metadata. Each remaining line is one result cell.
    $lines = @(
        ConvertTo-Json -InputObject $header -Depth 6 -Compress
        foreach ($record in $records) { ConvertTo-Json -InputObject $record -Compress }
    )
    [IO.File]::WriteAllLines((Join-Path $output "$File.provenance.jsonl"), [string[]]$lines)
}

function Set-Input($Cell, $Value) {
    if ($Value -is [bool]) {
        $Cell.Formula2 = if ($Value) { '=TRUE()' } else { '=FALSE()' }
    } elseif ($Value -is [string]) {
        if ($Value.StartsWith('=')) { $Cell.Formula2 = [string] $Value }
        else { $Cell.Value2 = [string] $Value }
    } else {
        $Cell.Value2 = [double] $Value
    }
}

function Write-Month($Sheet, $Values) {
    for ($i = 0; $i -lt $Values.Count; $i++) {
        $value = $Values[$i]
        if ($null -eq $value) { continue }
        $cell = $Sheet.Cells.Item(($i % 4) + 1, [int][Math]::Floor($i / 4) + 1)
        Set-Input $cell $value
    }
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
        version = [string] $excel.Version
        build = [string] $excel.Build
        fileVersion = (Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
        windowsAnsiCodePage = Get-ItemPropertyValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Nls\CodePage' 'ACP'
        generatedUtc = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
        generator = 'Build/Verification/New-ExcelCommonAnd3DOracles.ps1'
    }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $results = $book.Worksheets.Item(1)
        $results.Name = '3D Results'
        $feb = $book.Worksheets.Add([Type]::Missing, $results); $feb.Name = 'Feb'
        $march = $book.Worksheets.Add([Type]::Missing, $feb); $march.Name = 'March'
        $april = $book.Worksheets.Add([Type]::Missing, $march); $april.Name = "April's Close"
        $march.Visible = 0
        Write-Month $feb @(2.0, $null, $false, 'word', '=NA()', 2.0)
        Write-Month $march @(3.0, 'text', 0.0, $null, 4.0, '=1/0')
        Write-Month $april @(5.0, $true, -4.0, 6.0, 8.0)
        $results.Range('D1').Value2 = 11.0
        $results.Range('D2').Formula2 = '=FALSE()'

        $span = "'Feb:April''s Close'"
        $reverse = "'April''s Close:Feb'"
        [void]$book.Names.Add('AcrossMonths', "=$span!" + '$A$1:$A$4')
        [void]$book.Names.Add('AcrossMonthCell', "=$span!" + '$A$1')
        [void]$book.Names.Add('AcrossDivError', "=$span!" + '$B$2')
        $threeD = [ordered]@{
            'SUM direct single' = "SUM($span!A1)"
            'SUM reversed endpoints' = "SUM($reverse!A1)"
            'SUM named single' = 'SUM(AcrossMonthCell)'
        }
        foreach ($function in 'SUM','AVERAGE','AVERAGEA','MIN','MINA','MAX','MAXA','COUNT','COUNTA',
                              'PRODUCT','STDEV.S','STDEV.P','VAR.S','VAR.P') {
            $threeD["$function direct range"] = "$function($span!A1:A4)"
            $threeD["$function named range"] = "$function(AcrossMonths)"
            $threeD["$function mixed direct"] = "$function(D1:D2,$span!A1:A4,2,TRUE,""4"")"
            $threeD["$function mixed named single"] = "$function(AcrossMonthCell,D1,2)"
            $threeD["$function NA cell"] = "$function($span!B1)"
            $threeD["$function division error via name"] = "$function(AcrossDivError)"
        }
        foreach ($function in 'AVERAGE','AVERAGEA','MIN','MINA','MAX','MAXA','COUNT','COUNTA',
                              'PRODUCT','STDEV.S','STDEV.P','VAR.S','VAR.P') {
            $threeD["$function direct numeric single"] = "$function($span!A1)"
        }
        $threeD['MIN number and text range'] = "MIN($span!A1:A2)"
        $threeD['MINA number and text range'] = "MINA($span!A1:A2)"
        $threeD['MAX Boolean and text cell'] = "MAX($span!A2)"
        $threeD['MAXA Boolean and text cell'] = "MAXA($span!A2)"
        $threeD['SUM mixed error range forward'] = "SUM($span!B1:B2)"
        $threeD['SUM mixed error range reverse'] = "SUM($reverse!B1:B2)"
        Write-Cases $results $threeD

        Save-Oracle $book $threeD 'three-d-references' @{
            B1 = 'n 10'; B2 = 'n 10'; B3 = 'n 10'
            'AVERAGE direct range' = 'n 2'; 'AVERAGEA direct range' = 'n 1.3'
            'SUM NA cell' = 'e #N/A'; 'SUM division error via name' = 'e #DIV/0!'
            sheetOrder = "3D Results|Feb|March|April's Close"
            name = "$span!" + '$A$1:$A$4'; direct = "SUM($span!A1:A4)"
        }
        $interior = $book.Worksheets.Add([Type]::Missing, $march)
        $interior.Name = 'Added Month'
        Write-Month $interior @(11.0, -2.0, 'added', $false)
        Save-Oracle $book $threeD 'three-d-after-interior-insert' @{
            B1 = 'n 21'; B2 = 'n 21'; B3 = 'n 21'
            sheetOrder = "3D Results|Feb|March|Added Month|April's Close"
            name = "$span!" + '$A$1:$A$4'; direct = "SUM($span!A1:A4)"
        }
        $april.Delete()
        $shorter = "'Feb:Added Month'"
        Save-Oracle $book $threeD 'three-d-after-endpoint-delete' @{
            B1 = 'n 16'; B2 = 'n 16'; B3 = 'n 16'
            sheetOrder = '3D Results|Feb|March|Added Month'
            name = "$shorter!" + '$A$1:$A$4'; direct = "SUM($shorter!A1:A4)"
        }
    } finally { $book.Close($false) }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Common Functions'
        $flow = @(-100.0, $null, 'text', $true, 0.0, 40.0, 100.0, '=NA()', '=1/0', -100.0, 40.0, 100.0)
        for ($i = 0; $i -lt $flow.Count; $i++) {
            $value = $flow[$i]
            if ($null -eq $value) { continue }
            $cell = $sheet.Range("H$($i + 1)")
            Set-Input $cell $value
        }
        $sheet.Range('J1').Value2 = 'Abc'
        $sheet.Range('J2').Value2 = 'Xyz'
        $sheet.Range('K1').Value2 = 65.0
        $sheet.Range('K2').Value2 = 9.0
        $eAcute = [char]233
        $common = [ordered]@{
            'MIRR mixed cash-flow range' = 'MIRR(H1:H7,.1,.12)'
            'MIRR numeric zero retained' = 'MIRR({-100,0,40,100},.1,.12)'
            'MIRR skipped operands absent' = 'MIRR({-100,40,100},.1,.12)'
            'MIRR zero occurs last' = 'MIRR({-100,40,100,0},.1,.12)'
            'MIRR initial positive' = 'MIRR({40,-100,100},.1,.12)'
            'MIRR reversed cash flows' = 'MIRR({100,40,-100},.1,.12)'
            'MIRR all positive' = 'MIRR({1,2,3},.1,.12)'
            'MIRR all negative' = 'MIRR({-1,-2,-3},.1,.12)'
            'MIRR zero only' = 'MIRR({0,0},.1,.12)'
            'MIRR cash-flow NA' = 'MIRR(H1:H8,.1,.12)'
            'MIRR cash-flow division error' = 'MIRR(H9:H12,.1,.12)'
            'MIRR finance NA' = 'MIRR(H1:H7,NA(),.12)'
            'MIRR reinvest division error' = 'MIRR(H1:H7,.1,1/0)'
            'MIRR finance -100 percent' = 'MIRR(H1:H7,-1,.12)'
            'MIRR finance below -100 percent' = 'MIRR(H1:H7,-1.01,.12)'
            'MIRR later negative at -100 percent' = 'MIRR({40,-100,100},-1,.12)'
            'MIRR later negative below -100 percent' = 'MIRR({40,-100,100},-1.01,.12)'
            'MIRR reinvest -100 percent' = 'MIRR(H1:H7,.1,-1)'
            'MIRR reinvest below -100 percent' = 'MIRR(H1:H7,.1,-1.01)'
            'MIRR scalar rate coercion' = 'MIRR(H1:H7,"0.1",TRUE)'
        }
        $cumulative = [ordered]@{
            'end first period' = '.08/12,24,10000,1,1,0'
            'begin first period' = '.08/12,24,10000,1,1,1'
            'end bounded periods' = '.08/12,24,10000,3,8,0'
            'begin bounded periods' = '.08/12,24,10000,3,8,1'
            'end last period' = '.08/12,24,10000,24,24,0'
            'fractional periods' = '.08/12,24,10000,3.8,8.2,0'
            'fractional period count' = '.08/12,24.5,10000,3,8,0'
            'reversed periods' = '.08/12,24,10000,8,3,0'
            'reversed within same integer period' = '.08/12,24,10000,3.8,3.2,0'
            'fractional start below one' = '.08/12,24,10000,.9,2,0'
            'start zero' = '.08/12,24,10000,0,2,0'
            'start negative' = '.08/12,24,10000,-1,2,0'
            'end past period count' = '.08/12,24,10000,1,25,0'
            'fractional end past period count' = '.08/12,24,10000,1,24.9,0'
            'date serial within range' = '.08/12,24,10000,DATE(1900,1,1),2,0'
            'date serial outside range' = '.08/12,24,10000,1,DATE(2020,1,1),0'
            'zero rate' = '0,24,10000,1,2,0'
            'negative rate' = '-.01,24,10000,1,2,0'
            'zero period count' = '.08/12,0,10000,1,2,0'
            'negative period count' = '.08/12,-24,10000,1,2,0'
            'zero present value' = '.08/12,24,0,1,2,0'
            'negative present value' = '.08/12,24,-10000,1,2,0'
            'type outside 0 or 1' = '.08/12,24,10000,1,2,2'
            'fractional type' = '.08/12,24,10000,1,2,1.5'
            'numeric text arguments' = '"0.01","24","10000","3","8","1"'
            'Boolean start' = '.08/12,24,10000,TRUE,2,0'
            'Boolean type' = '.08/12,24,10000,1,2,TRUE'
            'Boolean reference type' = '.08/12,24,10000,1,2,H4'
            'nonnumeric text start' = '.08/12,24,10000,"bad",2,0'
            'empty reference start' = '.08/12,24,10000,H2,2,0'
            'error reference start' = '.08/12,24,10000,H8,2,0'
            'error scalar rate' = '1/0,24,10000,1,2,0'
            'error scalar type' = '.08/12,24,10000,1,2,NA()'
        }
        foreach ($function in 'CUMIPMT','CUMPRINC') {
            foreach ($case in $cumulative.GetEnumerator()) {
                $common["$function $($case.Key)"] = "$function($($case.Value))"
            }
        }
        $common += [ordered]@{
            'REPLACE ordinary' = 'REPLACE("ABCDE",2,2,"xy")'
            'REPLACE numeric text positions' = 'REPLACE("ABCDE","2","2","xy")'
            'REPLACE fractional positions' = 'REPLACE("ABCDE",2.9,1.9,"xy")'
            'REPLACE Boolean positions and replacement' = 'REPLACE("ABCDE",TRUE,TRUE,FALSE)'
            'REPLACE numeric source and replacement' = 'REPLACE(12345,2,2,99)'
            'REPLACE empty source' = 'REPLACE("",1,1,"xy")'
            'REPLACE blank replacement' = 'REPLACE("ABCDE",2,2,H2)'
            'REPLACE empty replacement' = 'REPLACE("ABCDE",2,2,"")'
            'REPLACE zero count' = 'REPLACE("ABCDE",2,0,"xy")'
            'REPLACE beyond end' = 'REPLACE("ABCDE",99,2,"xy")'
            'REPLACE zero start' = 'REPLACE("ABCDE",0,2,"xy")'
            'REPLACE negative count' = 'REPLACE("ABCDE",2,-1,"xy")'
            'REPLACE source error' = 'REPLACE(H8,2,1,"xy")'
            'REPLACE count error' = 'REPLACE("ABCDE",2,1/0,"xy")'
            'REPLACE source range' = 'REPLACE(J1:J2,2,1,"Z")'
            'REPLACE spill space' = $null
            'CHAR ASCII 65' = 'CHAR(65)'
            'CHAR ASCII 9' = 'CHAR(9)'
            'CHAR decimal truncation' = 'CHAR(65.9)'
            'CHAR numeric text' = 'CHAR("65")'
            'CHAR Boolean true' = 'CHAR(TRUE)'
            'CHAR Boolean false' = 'CHAR(FALSE)'
            'CHAR Windows ANSI 128' = 'CHAR(128)'
            'CHAR Windows ANSI 233' = 'CHAR(233)'
            'CHAR Windows ANSI 255' = 'CHAR(255)'
            'CHAR empty string' = 'CHAR("")'
            'CHAR blank reference' = 'CHAR(H2)'
            'CHAR zero' = 'CHAR(0)'
            'CHAR negative' = 'CHAR(-1)'
            'CHAR above 255' = 'CHAR(256)'
            'CHAR Excel error' = 'CHAR(H8)'
            'CHAR range' = 'CHAR(K1:K2)'
            'CHAR spill space' = $null
            'CODE ASCII A' = 'CODE("A")'
            'CODE ASCII tab' = 'CODE(CHAR(9))'
            'CODE Windows ANSI 128' = 'CODE(CHAR(128))'
            'CODE Windows e acute' = "CODE(""$eAcute"")"
            'CODE numeric' = 'CODE(65)'
            'CODE decimal' = 'CODE(2.9)'
            'CODE Boolean' = 'CODE(TRUE)'
            'CODE first character' = 'CODE("AB")'
            'CODE empty string' = 'CODE("")'
            'CODE blank reference' = 'CODE(H2)'
            'CODE Excel error' = 'CODE(H9)'
            'CODE range' = 'CODE(J1:J2)'
        }
        Write-Cases $sheet $common
        Save-Oracle $book $common 'common-functions' @{
            'MIRR all positive' = 'e #DIV/0!'; 'MIRR all negative' = 'n -1'
            'MIRR cash-flow NA' = 'e #N/A'; 'MIRR cash-flow division error' = 'e #DIV/0!'
            'CUMIPMT begin first period' = 'n 0'; 'CUMIPMT reversed periods' = 'e #NUM!'
            'CUMPRINC reversed periods' = 'e #NUM!'
            'REPLACE ordinary' = 'str AxyDE'; 'REPLACE count error' = 'e #DIV/0!'
            'CHAR ASCII 65' = 'str A'; 'CHAR ASCII 9' = "str `t"
            'CODE ASCII A' = 'n 65'; 'CODE ASCII tab' = 'n 9'
        }
    } finally { $book.Close($false) }
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
