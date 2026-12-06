#Requires -Version 5.1
# Replay with Windows desktop Excel in a new directory:
# powershell.exe -NoProfile -STA -File .\New-ExcelIterationThresholdEvidence.ps1 -OutputDirectory .\replay
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Windows desktop Excel is required.' }
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) { throw 'Choose a new output directory.' }
$null = New-Item -ItemType Directory -Path $destination
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class IterationExcelWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
"@

$manual = -4135
$automatic = -4105
$references = 'A1', 'B1', 'C1'
$spreadsheetNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Read-Part($zip, [string] $part) {
    $entry = $zip.GetEntry($part)
    if ($null -eq $entry) { return }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Attributes($node) {
    $attributes = [ordered]@{}
    foreach ($attribute in $node.Attributes) { $attributes[$attribute.Name] = $attribute.Value }
    $attributes
}

function Inspect-Package([string] $path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $workbookXml = Read-Part $zip 'xl/workbook.xml'
        $sheetXml = Read-Part $zip 'xl/worksheets/sheet1.xml'
        $chainXml = Read-Part $zip 'xl/calcChain.xml'
        $ns = [Xml.XmlNamespaceManager]::new($workbookXml.NameTable)
        $ns.AddNamespace('s', $spreadsheetNs)
        $cells = [ordered]@{}
        foreach ($cell in $sheetXml.SelectNodes('//s:sheetData/s:row/s:c', $ns)) {
            $typeAttribute = if ($cell.HasAttribute('t')) { $cell.GetAttribute('t') } else { $null }
            $formula = $cell.SelectSingleNode('s:f', $ns)
            $value = $cell.SelectSingleNode('s:v', $ns)
            $raw = if ($value) { $value.InnerText }
            $cacheKind = 'missing'
            $typedValue = $null
            if ($value) {
                switch ($typeAttribute) {
                    { $null -eq $_ -or $_ -eq 'n' } {
                        $cacheKind = 'number'
                        $typedValue = [double]::Parse($raw, [Globalization.NumberStyles]::Float, $invariant)
                    }
                    'e' { $cacheKind = 'error'; $typedValue = $raw }
                    'b' { $cacheKind = 'boolean'; $typedValue = [Xml.XmlConvert]::ToBoolean($raw) }
                    default { throw "Unexpected cache type '$typeAttribute' in $path" }
                }
            }
            $cells[$cell.GetAttribute('r')] = [ordered]@{
                typeAttribute = $typeAttribute
                formula = $(if ($formula) { $formula.InnerText } else { $null })
                rawValue = $raw
                cacheKind = $cacheKind
                typedValue = $typedValue
            }
        }
        [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            fileVersion = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:fileVersion', $ns))
            calcPr = Read-Attributes ($workbookXml.SelectSingleNode('/s:workbook/s:calcPr', $ns))
            calcChainPresent = $null -ne $chainXml
            calcChain = @(
                if ($chainXml) {
                    foreach ($entry in $chainXml.SelectNodes('/s:calcChain/s:c', $ns)) {
                        Read-Attributes $entry
                    }
                }
            )
            cells = $cells
        }
    } finally { $zip.Dispose() }
}

function Read-State {
    [ordered]@{
        calculationMode = [int] $excel.Calculation
        calculationState = [int] $excel.CalculationState
        calculateBeforeSave = [bool] $excel.CalculateBeforeSave
        iteration = [bool] $excel.Iteration
        maxIterations = [int] $excel.MaxIterations
        maxChange = [double] $excel.MaxChange
        A1 = $ranges['A1'].Value2
        B1 = $ranges['B1'].Value2
        C1 = $ranges['C1'].Value2
    }
}

function Save-Snapshot([string] $file) {
    $path = Join-Path $destination $file
    $before = Read-State
    if ($before.calculationMode -ne $manual -or $before.calculateBeforeSave) {
        throw "Save would run with unexpected calculation settings for $file."
    }
    $book.SaveCopyAs($path)
    $after = Read-State
    $package = Inspect-Package $path
    $matches = [ordered]@{}
    foreach ($reference in $references) {
        if (-not $package.cells.Contains($reference)) {
            $matches[$reference] = $null -eq $after[$reference]
        } else {
            $matches[$reference] = $package.cells[$reference].typedValue -ceq $after[$reference]
        }
    }
    [ordered]@{
        file = $file
        beforeSave = $before
        afterSave = $after
        cellsChangedDuringSave = @($references | Where-Object { $before[$_] -cne $after[$_] })
        cacheMatchesAfterSave = $matches
        package = $package
    }
}

function Invoke-Case([string] $name, [int] $count, [double] $change, [double] $inputValue,
                     [bool] $withDependent, [string] $formula, [bool] $iterate, [string] $operation) {
    $excel.Calculation = $manual
    $excel.CalculateBeforeSave = $false
    $excel.Iteration = $iterate
    $excel.MaxIterations = $count
    $excel.MaxChange = $change
    $sheet = $sheets = $null
    $ranges = [ordered]@{}
    $book = $books.Add(-4167)  # xlWBATWorksheet
    try {
        $excel.Calculation = $manual
        $excel.CalculateBeforeSave = $false
        $excel.Iteration = $iterate
        $excel.MaxIterations = $count
        $excel.MaxChange = $change
        $book.RemovePersonalInformation = $true
        $sheets = $book.Worksheets
        $sheet = $sheets.Item(1)
        foreach ($reference in $references) { $ranges[$reference] = $sheet.Range($reference) }
        $ranges['C1'].Value2 = 0.0
        $ranges['A1'].Formula = $formula
        if ($withDependent) { $ranges['B1'].Formula = '=A1*2' }
        $source = Save-Snapshot "$name-source.xlsx"

        if ($operation -eq 'automatic-edit-then-manual') { $excel.Calculation = $automatic }
        $beforeEdit = Read-State
        $ranges['C1'].Value2 = $inputValue
        $afterEdit = Read-State
        if ($operation -eq 'automatic-edit-then-manual') {
            # Switch immediately after reading the live values from the input edit.
            $excel.Calculation = $manual
        } else {
            $excel.Calculate()
        }

        $expected = Save-Snapshot "$name-expected.xlsx"
        Write-Host ("{0}: A1={1}, B1={2}" -f $name, $expected.beforeSave.A1, $expected.beforeSave.B1)
        [ordered]@{
            name = $name
            operation = $operation
            a1Formula = $formula
            b1Formula = $(if ($withDependent) { '=A1*2' } else { $null })
            source = $source
            beforeEdit = $beforeEdit
            afterEdit = $afterEdit
            expected = $expected
        }
    } finally {
        try { $book.Close($false) } finally {
            foreach ($object in @($ranges.Values) + @($sheet, $sheets, $book)) {
                if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
            }
        }
    }
}

$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $books = $control = $original = $null
$owned = $false
[uint32] $excelProcess = 0
try {
    $excel = New-Object -ComObject Excel.Application
    $null = [IterationExcelWindow]::GetWindowThreadProcessId([IntPtr] $excel.Hwnd, [ref] $excelProcess)
    if ($excelProcess -eq 0 -or $existing -contains [int] $excelProcess -or $excel.UserControl) {
        throw 'COM did not return a new automation-owned Excel process.'
    }
    $owned = $true
    Write-Host "Owned Excel PID $excelProcess"
    $books = $excel.Workbooks
    if ($excel.Visible -or $books.Count -ne 0) { throw 'Expected a hidden instance with no open workbooks.' }

    # Keep a blank workbook open so closing each case does not reset calculation settings.
    $control = $books.Add(-4167)
    $original = [ordered]@{}
    foreach ($name in 'MaxChange', 'MaxIterations', 'Iteration', 'Calculation', 'CalculateBeforeSave', 'EnableEvents', 'DisplayAlerts') {
        $original[$name] = $excel.$name
    }
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $exe = Get-Item -LiteralPath (Join-Path $excel.Path 'EXCEL.EXE')
    $identity = [ordered]@{
        applicationVersion = [string] $excel.Version
        applicationBuild = [string] $excel.Build
        calculationVersion = [int] $excel.CalculationVersion
        exeFileVersion = $exe.VersionInfo.FileVersion
        exeProductVersion = $exe.VersionInfo.ProductVersion
        exeSha256 = (Get-FileHash -LiteralPath $exe.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
        windowsVersion = [Environment]::OSVersion.Version.ToString()
        uiLanguageLcid = $excel.LanguageSettings.LanguageID(2)
        capturedAtUtc = [DateTime]::UtcNow.ToString('o')
    }
    $thresholds = @(
        @{ Name = 'a1-limit4'; Count = 2; Change = 4.0; InputValue = 8.0; WithDependent = $false }
        @{ Name = 'a1-limit4p25'; Count = 2; Change = 4.25; InputValue = 8.0; WithDependent = $false }
        @{ Name = 'b1-limit8'; Count = 2; Change = 8.0; InputValue = 8.0; WithDependent = $true }
        @{ Name = 'b1-limit8p25'; Count = 2; Change = 8.25; InputValue = 8.0; WithDependent = $true }
        @{ Name = 'b1-defaults'; Count = 100; Change = 0.001; InputValue = 16.0; WithDependent = $true }
    )
    $cases = @(
        foreach ($settings in $thresholds) {
            $case = $settings.Clone()
            $case.Name = "manual-$($settings.Name)"
            Invoke-Case @case -Formula '=(A1+C1)/2' -Iterate $true -Operation 'manual-calculate'
            $case.Name = "auto-$($settings.Name)"
            Invoke-Case @case -Formula '=(A1+C1)/2' -Iterate $true -Operation 'automatic-edit-then-manual'
        }
        Invoke-Case 'manual-sum-limit4p25' 2 4.25 8 $false '=SUM(A1,C1)/2' $true 'manual-calculate'
        Invoke-Case 'manual-iteration-disabled' 2 8.25 8 $true '=(A1+C1)/2' $false 'manual-calculate'
    )
    [ordered]@{
        replayScriptSha256 = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
        referenceEvidence = 'd6f27963eea98cb90cbd93cafe7b751284b71a87'
        excel = $identity
        cases = $cases
    } | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $destination 'observations.json') -Encoding UTF8
} finally {
    try {
        if ($owned -and $original) {
            foreach ($name in $original.Keys) { $excel.$name = $original[$name] }
            foreach ($name in $original.Keys) {
                if ($excel.$name -ne $original[$name]) { throw "Excel setting was not restored: $name" }
            }
        }
    } finally {
        try {
            if ($control) { $control.Close($false) }
        } finally {
            try {
                if ($owned) { $excel.Quit() }
            } finally {
                foreach ($object in @($control, $books, $excel)) {
                    if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
                }
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
            }
        }
    }
}
