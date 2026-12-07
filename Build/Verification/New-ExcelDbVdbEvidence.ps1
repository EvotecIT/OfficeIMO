#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory,

    [switch] $Capture
)

$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Windows desktop Excel with Formula2 is required.' }

function Read-ZipXml($Archive, [string] $Name) {
    $entry = $Archive.GetEntry($Name)
    if ($null -eq $entry) { throw "Missing XLSX part: $Name" }
    $stream = $entry.Open()
    try {
        $document = [xml]::new()
        $document.Load($stream)
        return $document
    } finally {
        $stream.Dispose()
    }
}

function Read-FormulaCaches([string] $Path, $CasesBySheet) {
    $errorCodes = @{
        '#NULL!' = 2000
        '#DIV/0!' = 2007
        '#VALUE!' = 2015
        '#REF!' = 2023
        '#NAME?' = 2029
        '#NUM!' = 2036
        '#N/A' = 2042
    }
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $book = Read-ZipXml $archive 'xl/workbook.xml'
        $rels = Read-ZipXml $archive 'xl/_rels/workbook.xml.rels'
        $strings = Read-ZipXml $archive 'xl/sharedStrings.xml'
        foreach ($sheet in $book.workbook.sheets.sheet) {
            $name = $sheet.GetAttribute('name')
            if (-not $CasesBySheet.Contains($name)) { throw "Unexpected worksheet: $name" }
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $relationship = $rels.Relationships.Relationship | Where-Object { $_.Id -ceq $id }
            $part = Read-ZipXml $archive ('xl/' + $relationship.Target)
            $cells = @{}
            foreach ($cell in $part.worksheet.sheetData.row.c) { $cells[$cell.r] = $cell }

            foreach ($row in 2,6,7,8,9) {
                $cell = $cells["F$row"]
                if ($cell.t -cne 's' -or $strings.sst.si[[int]$cell.v].t -cne $referenceText[$row]) {
                    throw "$name F$row must contain the original shared text."
                }
            }
            if ($cells.F3.t -cne 'b' -or $cells.F3.v -cne '1' -or
                ($cells.ContainsKey('F4') -and ($cells.F4.v -or $cells.F4.f -or $cells.F4.is)) -or
                $cells.F5.t -cne 'e' -or $cells.F5.v -cne '#N/A' -or $cells.F5.f -cne 'NA()') {
                throw "$name F3:F5 must contain Boolean TRUE, an empty cell, and a cached NA() error."
            }

            $row = 2
            foreach ($case in $CasesBySheet[$name]) {
                $address = "B$row"
                $label = $cells["A$row"]
                $cell = $cells[$address]
                if ($label.t -cne 's' -or $strings.sst.si[[int]$label.v].t -cne $case.Id -or
                    $null -eq $cell -or $cell.f -cne $case.Formula.Substring(1) -or
                    [string]::IsNullOrEmpty($cell.v)) {
                    throw "Missing or unexpected label, formula, or cache in $name $address for $($case.Id)."
                }
                $type = $cell.GetAttribute('t')
                $number = 0.0
                $errorCode = $null
                if ($type -ceq 'e' -and $errorCodes.ContainsKey($cell.v)) {
                    $errorCode = $errorCodes[$cell.v]
                } elseif ($type -cnotin '', 'n' -or
                    -not [double]::TryParse($cell.v, [Globalization.NumberStyles]::Float,
                        [Globalization.CultureInfo]::InvariantCulture, [ref]$number) -or
                    -not [double]::IsFinite($number)) {
                    throw "Unexpected cache in $name $address (t='$type', v='$($cell.v)')."
                }
                [ordered]@{
                    sheet = $name
                    cell = $address
                    id = $case.Id
                    formula = $cell.f
                    xmlType = if ($type -eq '') { $null } else { $type }
                    xmlValue = $cell.v
                    excelErrorCode = $errorCode
                }
                $row++
            }
        }
    } finally {
        $archive.Dispose()
    }
}

function Release-ComObject($Object) {
    if ($null -ne $Object) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

$replayInputs = Join-Path $PSScriptRoot 'ExcelDbVdb'
$casesBySheet = [ordered]@{ DB = @(); VDB = @() }
foreach ($line in (Get-Content -LiteralPath (Join-Path $replayInputs 'cases.tsv') | Select-Object -Skip 1)) {
    $sheetName, $id, $formula = $line.Split([char]9)
    if (-not $casesBySheet.Contains($sheetName) -or -not $id -or
        -not $formula.StartsWith("=$sheetName(") -or $id -in $casesBySheet[$sheetName].Id) {
        throw "Invalid case: $line"
    }
    $casesBySheet[$sheetName] += [pscustomobject]@{ Id = $id; Formula = $formula }
}
$referenceText = @{ 2 = '1000'; 6 = 'TRUE'; 7 = 'FALSE'; 8 = '1'; 9 = 'not numeric' }
$referenceLabels = @('Numeric text','Boolean TRUE','Empty cell','NA() error',
    'TRUE text','FALSE text','Numeric text for no_switch','Non-numeric text')

if (-not ('ExcelDbVdb.NativeWindow' -as [type])) {
    Add-Type -Namespace ExcelDbVdb -Name NativeWindow -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
'@
}
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$output = [IO.Path]::GetFullPath($OutputDirectory)
$workbookFile = 'excel-db-vdb.xlsx'
$workbookPath = Join-Path $output $workbookFile
$reportPath = Join-Path $output 'expected-caches.json'
if ((Test-Path -LiteralPath $workbookPath) -or (Test-Path -LiteralPath $reportPath)) {
    throw 'Choose an output directory without existing evidence files.'
}
[void][IO.Directory]::CreateDirectory($output)

$excel = $null
$process = $null
$workbooks = $null
$workbook = $null
$sheets = $null
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelProcessId = 0
    [void][ExcelDbVdb.NativeWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelProcessId)
    if ($excelProcessId -eq 0 -or $excelProcessId -in $existingExcelIds) {
        throw 'Could not identify a dedicated Excel process. Existing Excel is left alone.'
    }
    $process = Get-Process -Id $excelProcessId
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $producer = [ordered]@{
        application = 'Microsoft Excel for Windows'
        version = [string]$excel.Version
        build = [int]$excel.Build
        executableFileVersion = $process.MainModule.FileVersionInfo.FileVersion
        calculationVersion = [int]$excel.CalculationVersion
        formulaProperty = 'Range.Formula2'
        calculationMethod = 'Application.CalculateFullRebuild'
        fileFormat = 51
    }

    $workbooks = $excel.Workbooks
    $workbook = $workbooks.Add(-4167) # xlWBATWorksheet
    $workbook.RemovePersonalInformation = $true
    $workbook.PrecisionAsDisplayed = $false
    $sheets = $workbook.Worksheets
    $vdb = $sheets.Add([Type]::Missing, $sheets.Item(1))
    Release-ComObject $vdb

    $index = 1
    foreach ($name in $casesBySheet.Keys) {
        $sheet = $sheets.Item($index++)
        try {
            $sheet.Name = $name
            $sheet.Range('A1').Value2 = 'Case'
            $sheet.Range('B1').Value2 = 'Excel result'
            $sheet.Range('E1').Value2 = 'Referenced operand'
            $sheet.Range('F1').Value2 = 'Value'
            $sheet.Range('A1:B1').Font.Bold = $true
            $sheet.Range('E1:F1').Font.Bold = $true
            $sheet.Range('A:A').ColumnWidth = 45
            $sheet.Range('B:B').ColumnWidth = 24
            $sheet.Range('D:D').ColumnWidth = 3
            $sheet.Range('E:E').ColumnWidth = 27
            $sheet.Range('F:F').ColumnWidth = 16
            for ($offset = 0; $offset -lt $referenceLabels.Count; $offset++) {
                $row = $offset + 2
                $sheet.Range("E$row").Value2 = $referenceLabels[$offset]
            }
            foreach ($row in $referenceText.Keys) {
                $operand = $sheet.Range("F$row")
                try {
                    $operand.NumberFormat = '@'
                    $operand.Value2 = $referenceText[$row]
                } finally {
                    Release-ComObject $operand
                }
            }
            $sheet.Range('F3').Value2 = $true
            $sheet.Range('F5').Formula2 = '=NA()'
            $row = 2
            foreach ($case in $casesBySheet[$name]) {
                $sheet.Range("A$row").Value2 = $case.Id
                $sheet.Range("B$row").Formula2 = $case.Formula
                $row++
            }
        } finally {
            Release-ComObject $sheet
        }
    }
    $sheets.Item(1).Activate()
    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { throw 'Excel did not reach xlDone.' }
    $workbook.SaveAs($workbookPath, 51) # xlOpenXMLWorkbook
    Release-ComObject $sheets
    $sheets = $null
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null

    $caches = @(Read-FormulaCaches $workbookPath $casesBySheet)
    if ($caches.Count -ne ($casesBySheet.DB.Count + $casesBySheet.VDB.Count)) {
        throw 'The workbook must contain every case.'
    }
    $sha256 = (Get-FileHash -LiteralPath $workbookPath).Hash.ToLowerInvariant()

    # Open the same bytes in normal read-only mode and verify the displayed cells are readable.
    $workbook = $workbooks.Open($workbookPath, 0, $true)
    $sheets = $workbook.Worksheets
    foreach ($name in $casesBySheet.Keys) {
        $sheet = $sheets.Item($name)
        try {
            for ($row = 2; $row -le $casesBySheet[$name].Count + 1; $row++) {
                $displayed = $sheet.Range("B$row").Text
                if (-not $displayed -or $displayed -match '^#{4,}$') {
                    throw "$name B$row has an unreadable display value."
                }
            }
        } finally {
            Release-ComObject $sheet
        }
    }
    if ((Get-FileHash -LiteralPath $workbookPath).Hash -ine $sha256) {
        throw 'The read-only reopen changed the original file.'
    }
} finally {
    try {
        if ($null -ne $workbook) { $workbook.Close($false) }
    } finally {
        try {
            if ($null -ne $process) { $excel.Quit() }
        } finally {
            foreach ($item in @($sheets, $workbook, $workbooks, $excel)) {
                Release-ComObject $item
            }
            if ($null -ne $process) {
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
                if (-not $process.WaitForExit(15000)) {
                    throw "The owned Excel process $($process.Id) did not exit after Quit()."
                }
                $process.Dispose()
            }
        }
    }
}

$report = [ordered]@{
    producer = $producer
    workbook = $workbookFile
    sha256 = $sha256
    cases = $caches
}
$report | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $reportPath -Encoding utf8
if (-not $Capture) {
    $expected = Get-Content -Raw -LiteralPath (Join-Path $replayInputs 'expected-caches.json') | ConvertFrom-Json
    if ($expected.cases.Count -ne $caches.Count) { throw 'Replay case count changed.' }

    $differences = for ($index = 0; $index -lt $caches.Count; $index++) {
        $wanted = $expected.cases[$index]
        $actual = $caches[$index]
        foreach ($field in $actual.Keys) {
            if ($wanted.$field -cne $actual[$field]) {
                "$($wanted.sheet) $($wanted.cell) $($wanted.id) / $field expected '$($wanted.$field)', got '$($actual[$field])'"
            }
        }
    }
    if ($differences) { throw ("Replay cache differences:" + [Environment]::NewLine + ($differences -join [Environment]::NewLine)) }
    Write-Output "Matched all $($caches.Count) case labels, formulas and typed caches."
}
Write-Output "Excel $($producer.executableFileVersion) saved $($caches.Count) formula caches. SHA256 $sha256"
