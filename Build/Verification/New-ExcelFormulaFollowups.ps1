<#
.SYNOPSIS
Saves native Excel financial and 3D follow-up fixtures and verifies their caches.
.EXAMPLE
powershell -NoProfile -File Build/Verification/New-ExcelFormulaFollowups.ps1 -OutputDirectory D:\Scratch\ExcelFollowups
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$errorKinds = @{
    2007 = '#DIV/0!'; 2015 = '#VALUE!'; 2023 = '#REF!'; 2029 = '#NAME?'
    2036 = '#NUM!'; 2042 = '#N/A'; 2000 = '#NULL!'
}
$culture = [Globalization.CultureInfo]::InvariantCulture

function Assert-Equal($Actual, $Expected, [string] $Context) {
    if ($Actual -cne $Expected) { throw "$Context expected '$Expected', got '$Actual'." }
}

function Read-Part($Zip, [string] $Part) {
    $reader = [IO.StreamReader]::new($Zip.GetEntry($Part).Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Write-Cases($Sheet, $Cases) {
    $row = 0
    $rejected = [ordered]@{}
    foreach ($case in $Cases.GetEnumerator()) {
        $row++
        $address = "B$row"
        $Sheet.Range("A$row").Value2 = [string] $case.Key
        try {
            $Sheet.Range($address).Formula2 = '=' + $case.Value
        } catch {
            $exception = $_.Exception
            while ($exception.InnerException) { $exception = $exception.InnerException }
            if ($case.Key -notlike 'Chart*' -or $exception.HResult -ne -2146827284) {
                throw "Formula2 rejected $address ($($case.Key)) with HRESULT $($exception.HResult): $($exception.Message)"
            }
            $rejected[$address] = '{0:X8}' -f $exception.HResult
        }
    }
    $rejected
}

function Save-Oracle($Book, $Cases, $Rejected, [string] $Name, [hashtable] $Checks) {
    $excel.CalculateFullRebuild()
    Assert-Equal $excel.CalculationState 0 'Excel calculation state'
    $result = $Book.Worksheets.Item('Results')
    $names = [ordered]@{}
    foreach ($item in $Book.Names) {
        if ($item.Name -notlike '_xlfn.*') { $names[$item.Name] = $item.RefersTo }
    }
    $path = Join-Path $output "$Name.xlsx"
    $Book.SaveAs($path, 51)
    $stream = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    $zip = $null
    try {
        $sha256 = (Get-FileHash -InputStream $stream).Hash.ToLowerInvariant()
        $stream.Position = 0
        $zip = [IO.Compression.ZipArchive]::new($stream, 'Read')
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $sheets = @($workbook.workbook.sheets.sheet | ForEach-Object {
            $id = $_.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $rel = $rels.Relationships.Relationship | Where-Object Id -CEQ $id
            [ordered]@{ name = $_.GetAttribute('name'); part = 'xl/' + $rel.Target; kind = $rel.Type.Split('/')[-1] }
        })
        $definedNames = [ordered]@{}
        foreach ($nameNode in $workbook.GetElementsByTagName('definedName', $workbook.DocumentElement.NamespaceURI)) {
            $key = $nameNode.GetAttribute('name')
            $definedNames[$key] = $nameNode.InnerText
            Assert-Equal ("=" + $nameNode.InnerText) $names[$key] "$Name $key name formula"
        }
        Assert-Equal $definedNames.Count $names.Count "$Name name count"
        $external = @()
        foreach ($node in $workbook.GetElementsByTagName('externalReference', $workbook.DocumentElement.NamespaceURI)) {
            $id = $node.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $target = ($rels.Relationships.Relationship | Where-Object Id -CEQ $id).Target
            $relPart = 'xl/externalLinks/_rels/' + [IO.Path]::GetFileName($target) + '.rels'
            $link = (Read-Part $zip $relPart).Relationships.Relationship
            $kind = $link.Type.Split('/')[-1]
            if ($kind -notin 'xlPathMissing', 'externalLinkPath') { throw "$Name unexpected external relationship $kind." }
            $external += [ordered]@{ kind = $kind; target = [Uri]::UnescapeDataString($link.Target) }
        }
        $resultSheet = $sheets | Where-Object { $_.name -ceq 'Results' }
        $sheetXml = Read-Part $zip $resultSheet.part
        $cells = @{}
        foreach ($cell in $sheetXml.worksheet.sheetData.row.c) { $cells[$cell.GetAttribute('r')] = $cell }

        $records = [Collections.Generic.List[object]]::new()
        $row = 0
        foreach ($case in $Cases.GetEnumerator()) {
            $row++
            $address = "B$row"
            if ($Rejected.Contains($address)) {
                if ($cells.ContainsKey($address)) { throw "$Name $address parser rejection left a stored cell." }
                if ($Checks.ContainsKey($case.Key)) {
                    Assert-Equal "rejected $($Rejected[$address])" $Checks[$case.Key] "$Name $($case.Key)"
                }
                $records.Add(@($address, $case.Key, $case.Value, $null, $null, $null, $null, $Rejected[$address]))
                continue
            }
            $cell = $cells[$address]
            $com = $result.Range($address)
            $formula = $cell.GetElementsByTagName('f', $cell.NamespaceURI).Item(0).InnerText
            $formula2 = [string]$com.Formula2
            if ($formula -match '\[(\d+)\]') {
                if ($case.Key -notlike 'Chart*') { throw "$Name $address unexpectedly uses an external link." }
                $authored = [regex]::Match($case.Value, '^SUM\(([^!]+)!A1\)$').Groups[1].Value.Trim("'")
                Assert-Equal $external[[int]$Matches[1] - 1].target $authored "$Name $address external link target"
                if ($formula -notmatch '^SUM\(\[\d+\][^!]+!A1\)$') { throw "$Name $address external link does not reference the authored A1 cell: $formula" }
            } elseif ($case.Key -ceq 'Chart as first endpoint') {
                Assert-Equal $formula "SUM(HeadChart:'RightData'!A1)" "$Name $address unresolved name token"
            } else {
                Assert-Equal ($formula -creplace '_xlfn\.', '') ($formula2 -creplace '^=', '') "$Name $address formula"
            }
            $cache = $cell.GetElementsByTagName('v', $cell.NamespaceURI).Item(0).InnerText
            $type = $cell.GetAttribute('t')
            if (!$type) { $type = 'n' }
            $value = $com.Value2
            if ($value -is [int] -and $value -lt 0 -and $errorKinds.ContainsKey($value -band 65535)) {
                Assert-Equal $type 'e' "$Name $address error type"
                Assert-Equal $cache $errorKinds[$value -band 65535] "$Name $address error cache"
            } else {
                Assert-Equal $type 'n' "$Name $address numeric type"
                $number = [double]::Parse($cache, $culture)
                if ([Math]::Abs($number - [double]$value) -gt [Math]::Abs([double]$value) * 4E-15) {
                    throw "$Name $address COM value $value differs from XML value $cache."
                }
            }
            if ($Checks.ContainsKey($case.Key)) {
                Assert-Equal "$type $cache" $Checks[$case.Key] "$Name $($case.Key)"
            }
            $records.Add(@($address, $case.Key, $case.Value, $formula2, $formula, $type, $cache, $null))
        }
        if ($Checks.ContainsKey('span')) {
            Assert-Equal $definedNames.NumSpan $Checks.span "$Name named span"
            Assert-Equal $records[0][4] $Checks.direct "$Name direct span"
        }
        if ($Checks.ContainsKey('sheetTypes')) {
            Assert-Equal (($sheets | ForEach-Object { "$($_.name)=$($_.kind)" }) -join '|') $Checks.sheetTypes "$Name sheet order and types"
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        $stream.Dispose()
    }

    $metadata = $producer + [ordered]@{
        file = "$Name.xlsx"
        sha256 = $sha256
        sheets = $sheets
        definedNames = $definedNames
        externalLinks = $external
        cacheCount = $records.Count - $Rejected.Count
        columns = @('cell','case','inputFormula','savedFormula2','xmlFormula','cacheType','xmlValue','formula2RejectedHResult')
    }
    $lines = @(
        ConvertTo-Json -InputObject $metadata -Depth 6 -Compress
        foreach ($record in $records) { ConvertTo-Json -InputObject $record -Compress }
    )
    [IO.File]::WriteAllLines((Join-Path $output "$Name.provenance.jsonl"), [string[]]$lines)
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
        generator = 'Build/Verification/New-ExcelFormulaFollowups.ps1'
    }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Results'
        $sheet.Range('D1').Value2 = -100.0
        $sheet.Range('D2').Formula2 = '=NA()'
        $sheet.Range('D3').Formula2 = '=1/0'
        $sheet.Range('D4').Value2 = 120.0
        $sheet.Range('E1').Value2 = -100.0
        $sheet.Range('E2').Formula2 = '=1/0'
        $sheet.Range('E3').Formula2 = '=NA()'
        $sheet.Range('E4').Value2 = 120.0
        $financial = [ordered]@{
            'CUMIPMT tiny rate first period' = 'CUMIPMT(1E-18,24,1E20,1,1,0)'
            'CUMIPMT tiny rate entire term' = 'CUMIPMT(1E-18,24,1E20,1,24,0)'
            'CUMIPMT tiny rate last period' = 'CUMIPMT(1E-18,24,1E20,24,24,0)'
            'CUMPRINC large compound entire term' = 'CUMPRINC(0.125,400,1024,1,400,0)'
            'CUMPRINC large compound last five' = 'CUMPRINC(0.125,400,1024,396,400,0)'
            'CUMPRINC large compound last two' = 'CUMPRINC(0.125,400,1024,399,400,0)'
            'CUMPRINC large compound final period' = 'CUMPRINC(0.125,400,1024,400,400,0)'
            'CUMIPMT coercion then NA' = 'CUMIPMT("bad",24,10000,1,2,NA())'
            'CUMIPMT NA then coercion' = 'CUMIPMT(NA(),24,10000,1,2,"bad")'
            'CUMIPMT NA then division' = 'CUMIPMT(NA(),24,10000,1,2,1/0)'
            'CUMIPMT division then NA' = 'CUMIPMT(1/0,24,10000,1,2,NA())'
            'CUMPRINC coercion then NA' = 'CUMPRINC("bad",24,10000,1,2,NA())'
            'CUMPRINC NA then coercion' = 'CUMPRINC(NA(),24,10000,1,2,"bad")'
            'MIRR cash flows NA first' = 'MIRR(D1:D4,0.1,0.12)'
            'MIRR cash flows division first' = 'MIRR(E1:E4,0.1,0.12)'
            'MIRR cash flows plus finance division' = 'MIRR(D1:D4,1/0,0.12)'
            'MIRR cash flows plus reinvest NA' = 'MIRR(E1:E4,0.1,NA())'
            'MIRR cash flows plus finance coercion' = 'MIRR(D1:D4,"bad",0.12)'
            'MIRR finance NA then reinvest division' = 'MIRR({-100,120},NA(),1/0)'
            'MIRR finance division then reinvest NA' = 'MIRR({-100,120},1/0,NA())'
            'MIRR finance coercion then reinvest NA' = 'MIRR({-100,120},"bad",NA())'
            'MIRR finance NA then reinvest coercion' = 'MIRR({-100,120},NA(),"bad")'
        }
        $rejected = Write-Cases $sheet $financial
        Save-Oracle $book $financial $rejected 'financial-precision-and-errors' @{
            'CUMIPMT tiny rate first period' = 'n 0'; 'CUMIPMT tiny rate entire term' = 'n 0'
            'CUMIPMT tiny rate last period' = 'n 0'; 'CUMPRINC large compound entire term' = 'n -1024'
            'CUMIPMT coercion then NA' = 'e #VALUE!'; 'CUMIPMT NA then coercion' = 'e #N/A'
            'MIRR cash flows plus finance division' = 'e #DIV/0!'; 'MIRR cash flows plus reinvest NA' = 'e #N/A'
        }
    } finally { $book.Close($false) }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $result = $book.Worksheets.Item(1)
        $result.Name = 'Results'
        $left = $book.Worksheets.Add([Type]::Missing, $result); $left.Name = 'Left Data'
        $middle = $book.Worksheets.Add([Type]::Missing, $left); $middle.Name = 'Middle Data'
        $right = $book.Worksheets.Add([Type]::Missing, $middle); $right.Name = 'Right Data'
        $left.Range('A1').Value2 = 2.0
        $middle.Range('A1').Value2 = 3.0
        $right.Range('A1').Value2 = 5.0
        $middle.Range('B1').Value2 = 8.0
        [void]$book.Names.Add('NumSpan', "='Left Data:Right Data'!" + '$A$1')
        $threeD = [ordered]@{
            'SUM direct endpoint control' = "SUM('Left Data:Right Data'!A1)"
            'SUM named endpoint control' = 'SUM(NumSpan)'
        }
        foreach ($case in @(
            @('STDEV.S','B1','one number'), @('VAR.S','B1','one number'),
            @('STDEV.P','C1','only blanks'), @('VAR.P','C1','only blanks'),
            @('STDEV.P','B1','one number'), @('VAR.P','B1','one number')
        )) {
            $function, $cell, $label = $case
            $formula = "$function('Left Data:Right Data'!$cell)"
            $threeD["$function $label"] = $formula
            $threeD["$function $label IFERROR"] = "IFERROR($formula,777)"
        }
        $rejected = Write-Cases $result $threeD
        $checks = @{
            'SUM direct endpoint control' = 'n 10'; 'SUM named endpoint control' = 'n 10'
            'STDEV.S one number' = 'e #DIV/0!'; 'VAR.S one number' = 'e #DIV/0!'
            'STDEV.P only blanks' = 'e #DIV/0!'; 'VAR.P only blanks' = 'e #DIV/0!'
            'STDEV.S one number IFERROR' = 'n 777'; 'VAR.S one number IFERROR' = 'n 777'
            'STDEV.P only blanks IFERROR' = 'n 777'; 'VAR.P only blanks IFERROR' = 'n 777'
            'STDEV.P one number' = 'n 0'; 'VAR.P one number' = 'n 0'
            'STDEV.P one number IFERROR' = 'n 0'; 'VAR.P one number IFERROR' = 'n 0'
            span = "'Left Data:Right Data'!" + '$A$1'; direct = "SUM('Left Data:Right Data'!A1)"
        }
        Save-Oracle $book $threeD $rejected 'three-d-statistical-boundaries' $checks
        $right.Delete()
        $checks['SUM direct endpoint control'] = 'n 5'
        $checks['SUM named endpoint control'] = 'n 5'
        $checks.span = "'Left Data:Middle Data'!" + '$A$1'
        $checks.direct = "SUM('Left Data:Middle Data'!A1)"
        Save-Oracle $book $threeD $rejected 'three-d-after-worksheet-endpoint-delete' $checks
    } finally { $book.Close($false) }

    $book = $excel.Workbooks.Add(-4167)
    try {
        $result = $book.Worksheets.Item(1)
        $result.Name = 'Results'
        $left = $book.Worksheets.Add([Type]::Missing, $result); $left.Name = 'LeftData'
        $right = $book.Worksheets.Add([Type]::Missing, $left); $right.Name = 'RightData'
        $head = $book.Charts.Add($left); $head.Name = 'HeadChart'
        $inside = $book.Charts.Add($right); $inside.Name = 'InnerChart'
        $tail = $book.Charts.Add($right); $tail.Name = 'TailChart'
        $right.Move($tail)
        $left.Range('A1').Value2 = 2.0
        $right.Range('A1').Value2 = 5.0
        $chart = [ordered]@{
            'SUM chart in the interior' = 'SUM(LeftData:RightData!A1)'
            'Chart as first endpoint' = 'SUM(HeadChart:RightData!A1)'
            'Chart as final endpoint' = 'SUM(LeftData:TailChart!A1)'
            'Chart-to-chart endpoints' = 'SUM(HeadChart:TailChart!A1)'
            'Chart as first endpoint reversed' = 'SUM(RightData:HeadChart!A1)'
            'Chart as quoted first endpoint' = "SUM('HeadChart:RightData'!A1)"
            'Chart as quoted final endpoint' = "SUM('LeftData:TailChart'!A1)"
            'Chart alone' = 'SUM(HeadChart!A1)'
        }
        $rejected = Write-Cases $result $chart
        Save-Oracle $book $chart $rejected 'three-d-chart-endpoints' @{
            'SUM chart in the interior' = 'n 7'
            'Chart as first endpoint' = 'e #NAME?'
            'Chart as final endpoint' = 'rejected 800A03EC'
            'Chart-to-chart endpoints' = 'rejected 800A03EC'
            'Chart as first endpoint reversed' = 'rejected 800A03EC'
            'Chart as quoted first endpoint' = 'e #REF!'
            'Chart as quoted final endpoint' = 'e #REF!'
            'Chart alone' = 'rejected 800A03EC'
            sheetTypes = 'Results=worksheet|HeadChart=chartsheet|LeftData=worksheet|InnerChart=chartsheet|RightData=worksheet|TailChart=chartsheet'
        }
    } finally { $book.Close($false) }
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
