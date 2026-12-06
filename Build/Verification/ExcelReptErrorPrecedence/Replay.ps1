#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'This replay requires Windows desktop Excel with the Formula2 COM API.'
}

$cases = @(
    '=REPT(NA(),1000000)'
    '=IFERROR(REPT(NA(),1000000),99)'
    '=REPT(NA(),-1)'
    '=REPT(NA(),#DIV/0!)'
    '=REPT(#DIV/0!,NA())'
    '=REPT("a",1000000)'
    '=IFERROR(REPT("a",1000000),99)'
    '=REPT("",1000000)'
    '=REPT("a",-1)'
)

# Resolve through PowerShell so relative paths use its current location.
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
$null = New-Item -Path $outputPath -ItemType Directory -ErrorAction Stop
$workbookPath = Join-Path $outputPath 'rept-error-precedence.xlsx'

Add-Type -Name ExcelWindow -Namespace ReptEvidence -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
'@

$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$books = $null
$book = $null
$sheets = $null
$sheet = $null
$languages = $null
$ownsExcel = $false
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32] $excelProcessId = 0
    $windowThread = [ReptEvidence.ExcelWindow]::GetWindowThreadProcessId([IntPtr] $excel.Hwnd, [ref] $excelProcessId)
    if ($windowThread -eq 0 -or $excelProcessId -eq 0 -or $excelProcessId -in $existingExcelIds) {
        throw 'COM did not provide a dedicated Excel instance. Replay stopped before creating a workbook.'
    }

    $ownsExcel = $true
    $books = $excel.Workbooks
    if ($books.Count -ne 0) {
        throw 'The dedicated Excel instance already has a workbook open.'
    }

    $book = $books.Add(-4167) # xlWBATWorksheet
    $book.RemovePersonalInformation = $true
    $sheets = $book.Worksheets
    $sheet = $sheets.Item(1)
    $sheet.Name = 'REPT'
    for ($index = 0; $index -lt $cases.Count; $index++) {
        $cell = $sheet.Range("A$($index + 1)")
        try {
            $cell.Formula2 = $cases[$index]
            if ($cell.Formula2 -cne $cases[$index]) {
                throw "Formula2 readback differs at A$($index + 1)."
            }
        } finally {
            $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
        }
    }

    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) { # xlDone
        throw 'Excel did not report completed calculation after CalculateFullRebuild.'
    }

    $excelBinary = Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')
    $languages = $excel.LanguageSettings
    $provenance = [ordered] @{
        capturedUtc = [DateTime]::UtcNow.ToString('o')
        platform = 'Windows desktop Excel COM'
        windowsVersion = [Environment]::OSVersion.Version.ToString()
        powershellVersion = $PSVersionTable.PSVersion.ToString()
        excelVersion = [string] $excel.Version
        excelBuild = [string] $excel.Build
        excelExeFileVersion = $excelBinary.VersionInfo.FileVersion
        excelUiLanguageId = [int] $languages.LanguageID(2) # msoLanguageIDUI
        excelCalculationMode = [int] $excel.Calculation
        calculateFullRebuildState = [int] $excel.CalculationState
        api = 'Range.Formula2 -> Application.CalculateFullRebuild -> Workbook.SaveAs (51)'
    }
    $book.SaveAs($workbookPath, 51) # xlOpenXMLWorkbook
} finally {
    try {
        if ($null -ne $book) {
            $book.Close($false)
        }
    } finally {
        try {
            if ($ownsExcel) {
                $excel.Quit()
            }
        } finally {
            foreach ($object in @($languages, $sheet, $sheets, $book, $books, $excel)) {
                if ($null -ne $object) {
                    $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object)
                }
            }
        }
    }
}

$provenance.workbookSha256 = (Get-FileHash -LiteralPath $workbookPath -Algorithm SHA256).Hash.ToLowerInvariant()
$provenance.replaySha256 = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
$provenance | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $outputPath 'provenance.json') -Encoding UTF8

# Read the first and only worksheet directly from the saved ZIP. Preserve the
# distinction between an empty <v> payload, a missing <v>, and a numeric zero.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($workbookPath)
try {
    $reader = [IO.StreamReader]::new($zip.GetEntry('xl/worksheets/sheet1.xml').Open())
    try {
        [xml] $worksheet = $reader.ReadToEnd()
    } finally {
        $reader.Dispose()
    }
} finally {
    $zip.Dispose()
}

$namespaces = [Xml.XmlNamespaceManager]::new($worksheet.NameTable)
$namespaces.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
$caches = for ($index = 0; $index -lt $cases.Count; $index++) {
    $address = "A$($index + 1)"
    $savedCell = $worksheet.SelectSingleNode("//x:c[@r='$address']", $namespaces)
    $formula = $savedCell.SelectSingleNode('x:f', $namespaces)
    $value = $savedCell.SelectSingleNode('x:v', $namespaces)
    if ($null -eq $formula -or ('=' + $formula.InnerText) -cne $cases[$index]) {
        throw "Saved formula differs at $address."
    }
    if ($null -eq $value) {
        throw "No saved value element at $address."
    }
    [ordered] @{
        cell = $address
        formula = $formula.InnerText
        typeAttribute = $savedCell.GetAttribute('t')
        valueText = $value.InnerText
        valueXml = $value.OuterXml
    }
}
ConvertTo-Json -InputObject @($caches) | Set-Content -LiteralPath (Join-Path $outputPath 'caches.json') -Encoding UTF8
Write-Output $workbookPath
