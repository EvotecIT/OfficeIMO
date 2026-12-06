<#
.SYNOPSIS
Creates and verifies native Excel TOCOL, TOROW, WRAPROWS, WRAPCOLS and EXPAND caches.
.EXAMPLE
powershell -NoProfile -File Build/Verification/New-ExcelArrayReshapeOracle.ps1 -OutputDirectory D:\Scratch\ExcelArrayReshape
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$richNs = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
$spreadsheetNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$stride = 12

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

function Read-RichError($CacheMetadata, $RichValues, $RichStructures, [int] $Vm) {
    $entry = @($CacheMetadata.metadata.valueMetadata.bk)[$Vm - 1].rc
    $typeName = @($CacheMetadata.metadata.metadataTypes.metadataType)[[int]$entry.t - 1].name
    Assert-Equal $typeName 'XLRICHVALUE' "Value metadata type for vm=$Vm"
    $future = $CacheMetadata.metadata.futureMetadata | Where-Object name -CEQ $typeName
    $rvb = @($future.bk)[[int]$entry.v].GetElementsByTagName('rvb', $richNs).Item(0)
    $rich = $RichValues.GetElementsByTagName('rv', $richNs).Item([int]$rvb.GetAttribute('i'))
    $structure = $RichStructures.GetElementsByTagName('s', $richNs).Item([int]$rich.GetAttribute('s'))
    Assert-Equal $structure.GetAttribute('t') '_error' "Rich value structure for vm=$Vm"
    $values = $rich.GetElementsByTagName('v', $richNs)
    $keys = $structure.GetElementsByTagName('k', $richNs)
    $fields = [ordered]@{}
    for ($i = 0; $i -lt $keys.Count; $i++) {
        $fields[$keys.Item($i).GetAttribute('n')] = $values.Item($i).InnerText
    }
    $fields
}

$matrix = 'Inputs!H2:J4'
$flatten = [ordered]@{
    'scalar number' = '5'
    'scalar blank' = 'Inputs!I2'
    'row vector' = '{1,2,3}'
    'column vector' = '{1;2;3}'
    'mixed default' = $matrix
}
foreach ($mode in 0..3) {
    $flatten["mixed row-major ignore $mode"] = "$matrix,$mode,FALSE"
    $flatten["mixed column-major ignore $mode"] = "$matrix,$mode,TRUE"
}
$flatten += [ordered]@{
    'fractional array values' = '{1.25,2.75;3.5,-4.125},0,TRUE'
    'all blanks excluded' = 'Inputs!I7:I8,1'
    'all errors excluded' = 'Inputs!H7:H8,2'
    'all blanks and errors excluded' = 'Inputs!H7:I8,3'
    'rich error retained' = 'Inputs!H13:H15,0'
    'rich error excluded' = 'Inputs!H13:H15,2'
    'ignore omitted scan by column' = "$matrix,,TRUE"
    'ignore as numeric text' = "$matrix,""1"""
    'ignore as TRUE' = "$matrix,TRUE"
    'ignore as false' = "$matrix,FALSE"
    'ignore as blank reference' = "$matrix,Inputs!I2"
    'ignore as fractional below 1' = "$matrix,0.9"
    'ignore as fractional above 1' = "$matrix,1.9"
    'ignore as fractional above 3' = "$matrix,3.9"
    'negative fractional ignore' = "$matrix,-0.5"
    'negative ignore' = "$matrix,-1"
    'ignore above 3' = "$matrix,4"
    'huge ignore' = "$matrix,1E100"
    'invalid text ignore' = "$matrix,""bad"""
    'ignore error' = "$matrix,NA()"
    'scan as number 1' = "$matrix,0,1"
    'scan as number 0' = "$matrix,0,0"
    'scan as fractional nonzero' = "$matrix,0,0.5"
    'scan as text TRUE' = "$matrix,0,""TRUE"""
    'scan as text FALSE' = "$matrix,0,""FALSE"""
    'scan as numeric text' = "$matrix,0,""1"""
    'scan as blank reference' = "$matrix,0,Inputs!I2"
    'scan error' = "$matrix,0,1/0"
    'ignore and scan errors' = "$matrix,NA(),1/0"
    'invalid ignore before scan error' = "$matrix,4,1/0"
}

$wrap = [ordered]@{
    'scalar and default pad' = '5,2'
    'row vector default pad' = '{1,2,3,4,5},2'
    'column vector default pad' = '{1;2;3;4;5},2'
    'wrap count exceeds vector length' = '{1,2,3,4,5},7'
    'typed range and text pad' = 'Inputs!H11:L11,2,"pad"'
    'numeric text pad' = '{1,2,3,4,5},2,"12"'
    'Boolean pad' = '{1,2,3,4,5},2,FALSE'
    'numeric zero pad' = '{1,2,3,4,5},2,0'
    'true blank reference pad' = '{1,2,3,4,5},2,Inputs!I2'
    'empty string pad' = '{1,2,3,4,5},2,""'
    'division error pad needed' = '{1,2,3,4,5},2,1/0'
    'division error pad exact fit' = '{1,2,3,4},2,1/0'
    'rich error pad needed' = '{1,2,3,4,5},2,Inputs!H14'
    'rich error pad exact fit' = '{1,2,3,4},2,Inputs!H14'
    'text pad exact fit' = '{1,2,3,4},2,"unused"'
    'non-vector matrix literal' = '{1,2;3,4},2'
    'non-vector matrix with input errors' = 'Inputs!H2:J4,2'
    'fractional wrap count' = '{1,2,3,4,5},2.9'
    'fractional wrap count below one' = '{1,2,3,4,5},0.9'
    'zero wrap count' = '{1,2,3,4,5},0'
    'negative wrap count' = '{1,2,3,4,5},-1'
    'wrap count as numeric text' = '{1,2,3,4,5},"2"'
    'wrap count as TRUE' = '{1,2,3,4,5},TRUE'
    'wrap count as FALSE' = '{1,2,3,4,5},FALSE'
    'wrap count as blank reference' = '{1,2,3,4,5},Inputs!I2'
    'wrap count as invalid text' = '{1,2,3,4,5},"bad"'
    'wrap count and pad errors' = '{1,2,3,4,5},NA(),1/0'
}
$expand = [ordered]@{
    'scalar with default pad' = '5,2,3'
    'row vector with default pad' = '{1,2,3},2,4'
    'column vector with numeric pad' = '{1;2;3},4,2,0'
    'matrix with default pad' = '{1,2;3,4},3,4'
    'columns omitted' = '{1,2;3,4},3'
    'rows omitted' = '{1,2;3,4},,3'
    'both dimensions omitted with commas' = '{1,2;3,4},,'
    'only input argument' = '{1,2;3,4}'
    'omitted rows with string pad' = '{1,2;3,4},,3,"pad"'
    'both dimensions omitted and error pad' = '{1,2;3,4},,,1/0'
    'true blank reference pad' = '{1,2;3,4},3,3,Inputs!I2'
    'empty string pad' = '{1,2;3,4},3,3,""'
    'Boolean pad' = '{1,2;3,4},3,3,TRUE'
    'numeric text pad' = '{1,2;3,4},3,3,"12"'
    'division error pad needed' = '{1,2;3,4},3,3,1/0'
    'division error pad exact fit' = '{1,2;3,4},2,2,1/0'
    'rich error pad needed' = '{1,2;3,4},3,3,Inputs!H14'
    'rich error pad exact fit' = '{1,2;3,4},2,2,Inputs!H14'
    'text pad exact fit' = '{1,2;3,4},2,2,"unused"'
    'fractional dimensions' = '{1,2;3,4},3.9,4.9'
    'fraction just below input dimensions' = '{1,2;3,4},1.9,2'
    'rows smaller than input' = '{1,2;3,4},1,2'
    'columns smaller than input' = '{1,2;3,4},2,1'
    'zero rows' = '{1,2;3,4},0,2'
    'negative columns' = '{1,2;3,4},2,-1'
    'rows as numeric text' = '{1,2;3,4},"3",2'
    'rows as TRUE with scalar' = '5,TRUE,2'
    'rows as blank reference' = '{1,2;3,4},Inputs!I2,3'
    'invalid dimension and error pad' = '{1,2;3,4},"bad",3,1/0'
    'dimension and pad errors' = '{1,2;3,4},NA(),3,1/0'
    'mixed matrix with typed pad' = 'Inputs!H2:J4,4,4,FALSE'
}
$casesByFunction = [ordered]@{ TOCOL=$flatten; TOROW=$flatten; WRAPROWS=$wrap; WRAPCOLS=$wrap; EXPAND=$expand }

function Write-Cases($Sheet, [string] $Function, $Cases) {
    $row = 2
    $authored = [ordered]@{}
    foreach ($case in $Cases.GetEnumerator()) {
        $address = "B$row"
        $formula = "=$Function($($case.Value))"
        $Sheet.Range("A$row").Value2 = [string]$case.Key
        $hresult = $null
        try { $Sheet.Range($address).Formula2 = $formula }
        catch {
            $exception = $_.Exception
            while ($exception.InnerException) { $exception = $exception.InnerException }
            if ($case.Key -ne 'only input argument' -or $exception.HResult -ne -2146827284) { throw }
            $hresult = '{0:X8}' -f $exception.HResult
        }
        $authored[$address] = @($case.Key, $formula, $hresult)
        $row += $stride
    }
    ,$authored
}

function Observe-Cases($Sheet, $Cases) {
    $observed = [ordered]@{}
    foreach ($case in $Cases.GetEnumerator()) {
        $label, $inputFormula, $rejected = $case.Value
        $anchor = $Sheet.Range($case.Key)
        if ($rejected) {
            $observed[$case.Key] = @($label, $inputFormula, '', '', '', '', $rejected)
            continue
        }
        $area = $anchor
        if ($anchor.HasSpill) { $area = $anchor.SpillingToRange }
        if ($area.Rows.Count -ge $stride -or $area.Columns.Count -gt 9) { throw "Probe $label exceeds its block." }
        $bounds = $area.Address($false, $false)
        foreach ($cell in $area.Cells) {
            $address = $cell.Address($false, $false)
            if ($observed.Contains($address)) { throw "Overlapping probe output at $address." }
            $val = $cell.Value2
            $type = 'n'
            if ($val -is [string]) { $type = 'str' }
            elseif ($val -is [bool]) { $type = 'b'; $val = [string][int]$val }
            elseif ($val -is [int] -and ($val -band -65536) -eq -2146828288) {
                $type = 'e'
                $val = [string]$cell.Text
            }
            elseif ($null -eq $val) { throw "Missing COM value in $($Sheet.Name)!$address." }
            $formula = ''
            $spillRef = ''
            if ($address -eq $case.Key) { $formula = [string]$cell.Formula2; $spillRef = $bounds }
            $observed[$address] = @($label, $inputFormula, $formula, $spillRef, $type, $val, $null)
        }
    }
    ,$observed
}

$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw 'Specify a new output directory.' }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Excel is already running. Use an idle Excel session.' }
[void][IO.Directory]::CreateDirectory($output)
$file = 'array-reshape.xlsx'
$path = Join-Path $output $file
$observations = [ordered]@{}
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
        generator = 'Build/Verification/New-ExcelArrayReshapeOracle.ps1'
    }
    $book = $excel.Workbooks.Add(-4167)
    try {
        $inputs = $book.Worksheets.Item(1)
        $inputs.Name = 'Inputs'
        $inputs.Range('H2').Value2 = 1.0
        $inputs.Range('J2').Formula2 = '=""'
        $inputs.Range('H3').NumberFormat = '@'
        $inputs.Range('H3').Value2 = '12'
        $inputs.Range('I3').Formula2 = '=TRUE()'
        $inputs.Range('J3').Formula2 = '=NA()'
        $inputs.Range('H4').Formula2 = '=1/0'
        $inputs.Range('I4').Value2 = 2.5
        $inputs.Range('J4').Value2 = 0.0
        $inputs.Range('H7').Formula2 = '=NA()'
        $inputs.Range('H8').Formula2 = '=1/0'
        $inputs.Range('H11').Value2 = 1.0
        $inputs.Range('J11').Formula2 = '=""'
        $inputs.Range('K11').NumberFormat = '@'
        $inputs.Range('K11').Value2 = '12'
        $inputs.Range('L11').Formula2 = '=TRUE()'
        $inputs.Range('H13').Value2 = 1.0
        $inputs.Range('H14').Formula2 = '=TOCOL(I7:I8,1)'
        $inputs.Range('H15').Value2 = 2.0
        $authored = [ordered]@{}
        $previous = $inputs
        foreach ($function in $casesByFunction.Keys) {
            $sheet = $book.Worksheets.Add([Type]::Missing, $previous)
            $sheet.Name = $function
            $authored[$function] = Write-Cases $sheet $function $casesByFunction[$function]
            $previous = $sheet
        }
        $excel.CalculateFullRebuild()
        Assert-Equal $excel.CalculationState 0 'Excel calculation state'
        foreach ($function in $authored.Keys) {
            $observations[$function] = Observe-Cases $book.Worksheets.Item($function) $authored[$function]
        }
        $book.SaveAs($path, 51)
    } finally { $book.Close($false) }
} finally {
    try { if ($owned) { $excel.Quit() } }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}

$records = [Collections.Generic.List[object]]::new()
$zip = [IO.Compression.ZipFile]::OpenRead($path)
try {
    $workbook = Read-Part $zip 'xl/workbook.xml'
    $relationships = Read-Part $zip 'xl/_rels/workbook.xml.rels'
    $metadata = Read-Part $zip 'xl/metadata.xml'
    $richValues = Read-Part $zip 'xl/richData/rdrichvalue.xml'
    $richStructures = Read-Part $zip 'xl/richData/rdrichvaluestructure.xml'
    $sharedStrings = (Read-Part $zip 'xl/sharedStrings.xml').GetElementsByTagName('si', $spreadsheetNs)
    $sheetOrder = @($workbook.workbook.sheets.sheet | ForEach-Object { $_.GetAttribute('name') })
    Assert-Equal ($sheetOrder -join '|') 'Inputs|TOCOL|TOROW|WRAPROWS|WRAPCOLS|EXPAND' 'Workbook sheet order'
    foreach ($sheet in $workbook.workbook.sheets.sheet) {
        $name = $sheet.GetAttribute('name')
        if ($name -eq 'Inputs') { continue }
        $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $part = 'xl/' + ($relationships.Relationships.Relationship | Where-Object Id -CEQ $id).Target
        $worksheet = Read-Part $zip $part
        $cells = @{}
        foreach ($cell in $worksheet.worksheet.sheetData.row.c) { $cells[$cell.GetAttribute('r')] = $cell }
        foreach ($item in $observations[$name].GetEnumerator()) {
            $address = $item.Key
            $label, $authoredFormula, $formula2, $bounds, $type, $value, $rejected = $item.Value
            $cell = $cells[$address]
            if ($rejected) {
                if ($cell) { throw "Rejected formula $name!$address left a stored cell." }
                $records.Add(@($name,$address,$label,$authoredFormula,'','','','',$null,$null,$null,$rejected))
                continue
            }
            $f = $cell.GetElementsByTagName('f', $spreadsheetNs).Item(0)
            $storedFormula = ''
            $spill = ''
            if ($f) {
                $storedFormula = $f.InnerText
                $spill = $f.GetAttribute('ref')
                if ($spill) { Assert-Equal $f.GetAttribute('t') 'array' "$name $address formula type" }
            }
            Assert-Equal ($storedFormula -creplace '_xlfn\.', '') ($formula2 -creplace '^=', '') "$name $address formula"
            if ($spill -or $bounds -like '*:*') { Assert-Equal $spill $bounds "$name $address spill reference" }
            $v = $cell.GetElementsByTagName('v', $spreadsheetNs).Item(0)
            if ($null -eq $v) { throw "$name $address is missing its cache." }
            $raw = $v.InnerText
            $kind = $cell.GetAttribute('t')
            if (!$kind) { $kind = 'n' }
            $vm = $cell.GetAttribute('vm')
            $rich = $null
            $resolved = $raw
            if ($kind -eq 's') {
                $resolved = $sharedStrings.Item([int]$raw).InnerText
            } elseif ($kind -eq 'e' -and $vm) {
                $rich = Read-RichError $metadata $richValues $richStructures ([int]$vm)
                Assert-Equal $rich.errorType '13' "$name $address rich error type"
                $resolved = '#CALC!'
            }
            $effectiveKind = if ($kind -eq 's') { 'str' } else { $kind }
            Assert-Equal $effectiveKind $type "$name $address cache type"
            if ($type -eq 'n') {
                Assert-Equal ([double]::Parse($raw, [Globalization.CultureInfo]::InvariantCulture)) $value "$name $address numeric cache"
            } else {
                Assert-Equal $resolved $value "$name $address cache"
            }
            $records.Add(@($name,$address,$label,$authoredFormula,$storedFormula,$spill,$kind,$raw,$vm,$rich,$resolved,$null))
        }
    }
} finally { $zip.Dispose() }

$provenance = $producer + [ordered]@{
    file = $file
    sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
    sheets = $sheetOrder
    formulaCaseCount = @($records | Where-Object { $_[4] -or $_[11] }).Count
    cachedCellCount = @($records | Where-Object { !$_[11] }).Count
    richErrorCount = @($records | Where-Object { $_[9] }).Count
    columns = @('sheet','cell','case','inputFormula','xmlFormula','spillRef','cacheType','xmlValue','vm','richFields','resolvedValue','formula2RejectedHResult')
}
$lines = @(
    ConvertTo-Json -InputObject $provenance -Depth 6 -Compress
    foreach ($record in $records) { ConvertTo-Json -InputObject $record -Depth 6 -Compress }
)
[IO.File]::WriteAllLines((Join-Path $output 'array-reshape.provenance.jsonl'), [string[]]$lines)
