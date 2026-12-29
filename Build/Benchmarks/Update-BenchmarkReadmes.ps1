<#
.SYNOPSIS
Refreshes the CSV and Excel benchmark tables embedded in project READMEs from the benchmark evidence catalog.

.DESCRIPTION
Each marker-delimited block shows the published run of its comparisons on one platform and framework, rendered by
PowerForge's Update-BenchmarkDocument from Website/static/data/benchmarks/evidence/index.json. A comparison without
a published run on that platform shows a "no published run yet" line, so a README never quotes diagnostic or
unpublished numbers. Measure with Build/Run-LibraryComparisonBenchmarks.ps1 and merge the results first; this
script measures nothing. Under each table it states the same count as the benchmark pages: OfficeIMO against the
fastest other library in every variant, with overlapping 95% intervals as even. The averages PowerForge renders are
left out, because an average can favour the library that wins a few variants by a lot.

.PARAMETER Platform
Platform whose published runs are shown: windows, linux or macos.

.PARAMETER Framework
Target framework whose published runs are shown.

.PARAMETER CatalogPath
Evidence catalog to render from.

.PARAMETER PowerForgeRoot
Optional PowerForge source checkout at the pinned commit, used by the shared initializer.

.EXAMPLE
./Build/Benchmarks/Update-BenchmarkReadmes.ps1

.EXAMPLE
./Build/Benchmarks/Update-BenchmarkReadmes.ps1 -Platform macos
#>
[CmdletBinding()]
param(
    [ValidateSet('windows', 'linux', 'macos')]
    [string] $Platform = 'windows',
    [ValidateSet('net10.0')]
    [string] $Framework = 'net10.0',
    [string] $CatalogPath = (Join-Path $PSScriptRoot '../../Website/static/data/benchmarks/evidence/index.json'),
    [string] $PowerForgeRoot = $env:POWERFORGE_ROOT
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$repositoryRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$null = & (Join-Path $repositoryRoot 'Build/Build-BenchmarkData.ps1')
$CatalogPath = (Resolve-Path -LiteralPath $CatalogPath).ProviderPath
& (Join-Path $repositoryRoot 'Build/Initialize-BenchmarkPowerForge.ps1') -PowerForgeRoot $PowerForgeRoot | Out-Null

$blocks = @(
    @{
        Path = 'Sources/OfficeIMO.Csv.Benchmarks/README.md'
        BlockId = 'officeimo-csv-benchmark-table'
        Comparison = @('markpflug-65k-csv-decoded', 'csv-25k-datareader-write')
    }
    @{
        Path = 'Sources/OfficeIMO.Excel.Benchmarks/README.md'
        BlockId = 'officeimo-excel-benchmark-table'
        Comparison = @('markpflug-65k-xlsx-typed', 'markpflug-65k-xlsb-typed', 'markpflug-65k-xls-typed', 'xlsx-25k-datareader-write')
    }
)
. (Join-Path $repositoryRoot 'Build/BenchmarkData.ps1')
$entries = @((Get-Content -LiteralPath $CatalogPath -Raw -Encoding UTF8 | ConvertFrom-Json -Depth 30).entries |
        Where-Object { $_.publish -and $_.platform -eq $Platform -and $_.framework -eq $Framework })
$comparisons = @{}
foreach ($file in Get-BenchmarkComparisonFiles) { $comparisons[$file.Id] = $file.Data }

function Get-BenchmarkCountLine {
    # The pages' count for one comparison: its variants without the modes and other cases that are never counted.
    param([Parameter(Mandatory)] [object] $Entry, [Parameter(Mandatory)] [object] $Page)

    $words = { param($kind, $name) $null -ne $Page.PSObject.Properties[$kind] -and $null -ne $Page.$kind.PSObject.Properties[$name] }
    $count = [ordered]@{ faster = 0; even = 0; slower = 0 }
    $counted = @($Entry.cells | Where-Object { $_.publishable -and -not (& $words 'modes' $_.case) -and -not (& $words 'other' $_.case) })
    $variants = $counted | Group-Object {
        $case = $_.case
        $shown = (& $words 'values' 'Case') -and $Page.values.Case.PSObject.Properties[$case] ? $Page.values.Case.$case : $case
        "$shown|" + (@($_.parameters.PSObject.Properties | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join '&')
    }
    foreach ($variant in $variants) {
        $mine = $variant.Group | Where-Object library -eq 'OfficeIMO' | Select-Object -First 1
        $best = $variant.Group | Where-Object library -ne 'OfficeIMO' | Sort-Object valueMs | Select-Object -First 1
        if (-not $mine -or -not $best) { continue }
        $overlap = $mine.confidenceInterval -and $best.confidenceInterval -and
            $mine.confidenceInterval.lowerMs -le $best.confidenceInterval.upperMs -and $best.confidenceInterval.lowerMs -le $mine.confidenceInterval.upperMs
        $count[$overlap -or $mine.valueMs -eq $best.valueMs ? 'even' : $mine.valueMs -lt $best.valueMs ? 'faster' : 'slower']++
    }
    $total = $count.faster + $count.even + $count.slower
    if ($total -eq 0) { return }
    $verdicts = [ordered]@{ faster = 'fastest'; even = 'about even with the fastest'; slower = 'slower than the fastest' }
    if ($total -eq 1) { return "- **OfficeIMO is $($verdicts[@($count.Keys | Where-Object { $count[$_] })[0]])**" }
    $parts = @($count.Keys | Where-Object { $count[$_] } | ForEach-Object { "$($verdicts[$_]) in $($count[$_])" })
    "- **OfficeIMO is $($parts -join ', ') of $total variants**"
}

foreach ($block in $blocks) {
    $path = Join-Path $repositoryRoot $block.Path
    Update-BenchmarkDocument `
        -Path $path `
        -BlockId $block.BlockId `
        -Catalog $CatalogPath `
        -Comparison $block.Comparison `
        -Platform $Platform `
        -Framework $Framework

    # Each comparison is a heading; PowerForge's averages are the bold bullets below its table.
    $lines = @{}
    foreach ($id in $block.Comparison) {
        $entry = $entries | Where-Object comparisonId -eq $id | Select-Object -First 1
        if ($entry) { $lines[$comparisons[$id].title] = Get-BenchmarkCountLine -Entry $entry -Page $comparisons[$id].page }
    }
    $text = [System.IO.File]::ReadAllText($path)
    $start = $text.IndexOf("<!-- $($block.BlockId):start -->")
    $end = $text.IndexOf("<!-- $($block.BlockId):end -->")
    $newLine = $text.Contains("`r`n") ? "`r`n" : "`n"
    $title = ''
    $rendered = foreach ($line in $text.Substring($start, $end - $start) -split '\r?\n') {
        if ($line -match '^#### (.+)$') { $title = $Matches[1] }
        if ($line -match '^- \*\*') {
            if ($lines[$title]) { $lines[$title]; $lines.Remove($title) }
            continue
        }
        $line
    }
    [System.IO.File]::WriteAllText($path, $text.Substring(0, $start) + ($rendered -join $newLine) + $text.Substring($end))
}
