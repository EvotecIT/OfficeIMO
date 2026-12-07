#Requires -Version 7.0
<#
.SYNOPSIS
Checks the iterative-calculation evidence against the saved XLSX packages.

.DESCRIPTION
Reads every XLSX with System.IO.Compression and compares it with observations.json:
file hash and length, cached cell values and types, calcPr, calcChain, the live
values Excel reported before and after each save, warm-cache continuity and the
reopen replays. Excel is not started. Prints the number of passed checks and
exits with 1 when any check fails. Requires PowerShell 7 because the Windows
PowerShell JSON reader does not round-trip every recorded double exactly.
#>
[CmdletBinding()]
param(
    [string] $Directory = (Join-Path $PSScriptRoot 'fixtures')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$invariant = [Globalization.CultureInfo]::InvariantCulture
$main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:passed = 0
$script:failures = [Collections.Generic.List[string]]::new()

function Check([bool] $condition, [string] $message) {
    if ($condition) { $script:passed++ } else { $script:failures.Add($message) }
}

function Read-Part($zip, [string] $name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Package([string] $path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $ns = [Xml.XmlNamespaceManager]::new($workbook.NameTable)
        $ns.AddNamespace('s', $main)
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $relNs = [Xml.XmlNamespaceManager]::new($rels.NameTable)
        $relNs.AddNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $cells = @{}
        foreach ($sheet in $workbook.SelectNodes('/s:workbook/s:sheets/s:sheet', $ns)) {
            $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $target = $rels.SelectSingleNode("/p:Relationships/p:Relationship[@Id='$id']", $relNs).GetAttribute('Target')
            $sheetXml = Read-Part $zip ('xl/' + $target.TrimStart('/').Replace('xl/', ''))
            $sheetNs = [Xml.XmlNamespaceManager]::new($sheetXml.NameTable)
            $sheetNs.AddNamespace('s', $main)
            foreach ($cell in $sheetXml.SelectNodes('//s:sheetData/s:row/s:c', $sheetNs)) {
                $formula = $cell.SelectSingleNode('s:f', $sheetNs)
                $value = $cell.SelectSingleNode('s:v', $sheetNs)
                $cells["$($sheet.GetAttribute('name'))!$($cell.GetAttribute('r'))"] = [pscustomobject]@{
                    t = $(if ($cell.HasAttribute('t')) { $cell.GetAttribute('t') } else { $null })
                    f = $(if ($formula) { $formula.InnerText } else { $null })
                    v = $(if ($value) { $value.InnerText } else { $null })
                }
            }
        }
        $calcPr = @{}
        foreach ($a in $workbook.SelectSingleNode('/s:workbook/s:calcPr', $ns).Attributes) { $calcPr[$a.Name] = $a.Value }
        $chain = Read-Part $zip 'xl/calcChain.xml'
        $chainText = if ($chain) {
            $chainNs = [Xml.XmlNamespaceManager]::new($chain.NameTable)
            $chainNs.AddNamespace('s', $main)
            @($chain.SelectNodes('/s:calcChain/s:c', $chainNs) | ForEach-Object {
                @($_.Attributes | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ','
            }) -join ';'
        }
        [pscustomobject]@{ cells = $cells; calcPr = $calcPr; chain = $chainText }
    } finally { $zip.Dispose() }
}

function Get-RecordedChain($package) {
    @($package.calcChain | ForEach-Object { @($_.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ',' }) -join ';'
}

function Get-FormulaValues($state) {
    $values = [ordered]@{}
    foreach ($p in $state.cells.PSObject.Properties) {
        if ($p.Value.formula) { $values[$p.Name] = $(if ($p.Value.isError) { $p.Value.text } else { $p.Value.value2 }) }
    }
    $values | ConvertTo-Json -Compress
}

function Test-Cells([string] $label, $state, $actual) {
    foreach ($p in $state.cells.PSObject.Properties) {
        $live = $p.Value
        $cell = $actual.cells[$p.Name]
        if ($null -eq $live.value2) { Check ($null -eq $cell -or $null -eq $cell.v) "$label $($p.Name): expected empty cell"; continue }
        Check ($null -ne $cell) "$label $($p.Name): cell missing"
        if ($null -eq $cell) { continue }
        if ($live.isError) {
            Check ($cell.t -eq 'e' -and $cell.v -eq $live.text) "$label $($p.Name): error cache $($cell.t)/$($cell.v) differs from $($live.text)"
        } else {
            Check ($null -eq $cell.t) "$label $($p.Name): numeric cell has t=$($cell.t)"
            Check ([double]::Parse($cell.v, $invariant) -eq [double] $live.value2) "$label $($p.Name): cached $($cell.v) differs from live $($live.value2)"
        }
        $expectedFormula = if ($live.formula) { $live.formula.TrimStart('=') } else { $null }
        Check ($cell.f -eq $expectedFormula) "$label $($p.Name): formula $($cell.f) differs from $expectedFormula"
    }
}

function Test-Save([string] $label, [string] $file, $recordedPackage, $beforeSave, $afterSave, $case, [string] $calcId) {
    $path = Join-Path $Directory $file
    Check (Test-Path -LiteralPath $path) "$label missing"
    if (-not (Test-Path -LiteralPath $path)) { return }
    Check ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant() -eq $recordedPackage.sha256) "$label SHA-256 differs"
    Check ((Get-Item -LiteralPath $path).Length -eq [long] $recordedPackage.length) "$label length differs"
    $actual = Read-Package $path
    if ($beforeSave) {
        Check ((Get-FormulaValues $beforeSave) -eq (Get-FormulaValues $afterSave)) "$label save changed live values"
    }
    Test-Cells $label $afterSave $actual
    Check ($actual.chain -eq (Get-RecordedChain $recordedPackage)) "$label calcChain differs from observations"
    Check ($null -ne $actual.chain) "$label calcChain missing"
    $calcPr = $actual.calcPr
    Check ($calcPr['calcMode'] -eq 'manual') "$label calcMode"
    Check ($calcPr['calcOnSave'] -eq '0') "$label calcOnSave"
    Check ($calcPr['calcId'] -eq $calcId) "$label calcId"
    Check ($calcPr['iterate'] -eq $(if ($case.iteration) { '1' } else { $null })) "$label iterate"
    $count = if ($case.maxIterations -eq 100) { $null } else { [string] $case.maxIterations }
    Check ($calcPr['iterateCount'] -eq $count) "$label iterateCount"
    if ([double] $case.maxChange -eq 0.001) { Check (-not $calcPr.ContainsKey('iterateDelta')) "$label iterateDelta" }
    else { Check ([double]::Parse($calcPr['iterateDelta'], $invariant) -eq [double] $case.maxChange) "$label iterateDelta" }
    foreach ($state in @($beforeSave, $afterSave) | Where-Object { $_ }) {
        Check ($state.calculationMode -eq -4135 -and -not $state.calculateBeforeSave) "$label live settings"
        Check ($state.maxIterations -eq $case.maxIterations -and [double] $state.maxChange -eq [double] $case.maxChange -and $state.iteration -eq $case.iteration) "$label live iteration settings"
    }
}

$observations = Get-Content -LiteralPath (Join-Path $Directory 'observations.json') -Raw | ConvertFrom-Json
$excel = $observations.excel
$calcId = [string] $excel.calculationVersion
Check ($excel.exeFileVersion -like "16.0.$($excel.applicationBuild).*") 'Excel build matches EXCEL.EXE file version'
Check ($excel.applicationVersion -eq '16.0') 'Excel application version'

$referenced = [Collections.Generic.List[string]]::new()
$casesByName = @{}
foreach ($case in $observations.cases) {
    $casesByName[$case.name] = $case
    $saves = @{}
    $lastLive = $null
    $calculations = 0
    foreach ($step in $case.steps) {
        if ($step.operation -eq 'save') {
            $referenced.Add($step.file)
            $label = $step.file
            if ($lastLive) { Check ((Get-FormulaValues $lastLive) -eq (Get-FormulaValues $step.beforeSave)) "$label live values differ from the preceding step" }
            Test-Save $label $step.file $step.package $step.beforeSave $step.afterSave $case $calcId
            $saves[($step.file -replace "^$([regex]::Escape($case.name))-", '' -replace '\.xlsx$', '')] = $step
            $lastLive = $step.afterSave
        } else {
            if ($step.operation -in 'calculate', 'rebuild') { $calculations++ }
            $lastLive = $step.after
        }
    }
    Check ($saves.ContainsKey('source') -and $saves.ContainsKey('expected')) "$($case.name) has source and expected"
    $expectedCalculations = if ($case.scenario -eq 'warm') { 2 } else { 1 }
    Check ($calculations -eq $expectedCalculations) "$($case.name) explicit calculation count"
    if ($case.scenario -eq 'warm') {
        Check ((Get-FormulaValues $saves['warm'].afterSave) -eq (Get-FormulaValues $saves['source'].afterSave)) "$($case.name) input edit after warm calculation changed formula values"
    }
}
foreach ($reopen in $observations.reopened) {
    $referenced.Add($reopen.file)
    $case = $casesByName[$reopen.name -replace '^reopen-', '']
    $source = $case.steps | Where-Object { $_.file -eq $reopen.inputFile }
    $expected = $case.steps | Where-Object { $_.file -eq "$($case.name)-expected.xlsx" }
    Check ((Get-FormulaValues $reopen.afterOpen) -eq (Get-FormulaValues $source.afterSave)) "$($reopen.name) opened values differ from source"
    Check ((Get-FormulaValues $reopen.afterCalculate) -eq (Get-FormulaValues $expected.afterSave)) "$($reopen.name) recalculated values differ from original expected"
    Test-Save $reopen.file $reopen.file $reopen.package $reopen.afterCalculate $reopen.afterSave $case $calcId
}
$files = @(Get-ChildItem -LiteralPath $Directory -Filter *.xlsx | ForEach-Object Name)
Check ($files.Count -eq $referenced.Count) "XLSX count $($files.Count) differs from $($referenced.Count) observations"
Check (@($referenced | Group-Object | Where-Object Count -gt 1).Count -eq 0) 'Each XLSX is recorded once'
foreach ($file in $files) { Check ($referenced.Contains($file)) "$file is not recorded in observations.json" }

foreach ($failure in $script:failures) { Write-Host "FAIL $failure" }
Write-Host "Workbooks: $($files.Count); cases: $(@($observations.cases).Count); reopened: $(@($observations.reopened).Count)"
Write-Host "Checks passed: $script:passed; failed: $($script:failures.Count)"
if ($script:failures.Count) { exit 1 }
