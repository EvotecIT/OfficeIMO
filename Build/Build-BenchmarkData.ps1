<#
.SYNOPSIS
Checks the benchmark data files and builds the combined files other tools read.
.DESCRIPTION
The data is one JSON file per comparison, compared library and recorded lane under Build/Benchmarks. This script
checks them and writes three files that Git ignores:
- Build/benchmark-declarations.json, which PowerForge checks results against;
- Website/static/data/benchmarks/evidence/index.json, the evidence catalog of the website and the README tables;
- Website/data/benchmark_wording.json, the words of the benchmark pages.
The website build, the runner, the merge and the README update run it themselves.
.PARAMETER Check
Only checks the data files; writes nothing. It cannot be combined with -RecordResults.
.PARAMETER AllowUndeclaredRuns
Accepts recorded runs of comparisons that were removed. The merge uses it to withdraw them.
.PARAMETER RecordResults
Records the results a stopped run left in the evidence catalog, then builds the files.
.EXAMPLE
./Build/Build-BenchmarkData.ps1
.EXAMPLE
./Build/Build-BenchmarkData.ps1 -Check
#>
[CmdletBinding()]
param([switch] $Check, [switch] $AllowUndeclaredRuns, [switch] $RecordResults)

$ErrorActionPreference = 'Stop'
if ($Check -and $RecordResults) { throw '-Check writes nothing, so it cannot be combined with -RecordResults.' }
# The data files leave optional properties out, and a caller's strict mode would refuse to read them.
Set-StrictMode -Off
. (Join-Path $PSScriptRoot 'BenchmarkDeclarations.ps1')

if ($RecordResults) {
    $lanes = @((Get-BenchmarkUnrecordedResults).LaneKey | Where-Object { $_ })
    if ($lanes.Count -gt 0) { Save-BenchmarkRuns -CatalogPath $script:BenchmarkCatalogPath -Lane $lanes }
}
$problems = @(Get-BenchmarkDataProblems -AllowUndeclaredRuns:$AllowUndeclaredRuns)
if ($problems.Count -gt 0) {
    throw "The benchmark data in Build/Benchmarks has $($problems.Count) problem(s):`n- $($problems -join "`n- ")"
}
$declarations = New-BenchmarkDeclarationDocument
if (-not $Check) {
    $utf8 = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText((Join-Path $PSScriptRoot 'benchmark-declarations.json'),
        (($declarations | ConvertTo-Json -Depth 12) -replace "`r`n", "`n") + "`n", $utf8)
    $website = Join-Path $PSScriptRoot '../Website'
    Write-BenchmarkCatalog -Declarations $declarations -Path (Join-Path $website 'static/data/benchmarks/evidence/index.json')

    $words = [ordered]@{ comparisons = [ordered]@{}; unpublished = [ordered]@{}; libraries = [ordered]@{}; versions = [ordered]@{}; processors = [ordered]@{} }
    $runs = @(Get-BenchmarkRunFiles | Where-Object { $_.Data.entry.publish } | ForEach-Object { $_.Data.entry })
    $published = @($runs.comparisonId)
    # A library can be updated between two runs, so each run names the versions it measured.
    foreach ($run in $runs) {
        $versions = [ordered]@{}
        foreach ($library in $declarations.libraries) {
            $package = @($run.provenance.packages | Where-Object name -eq $library.package)
            if (-not $package) { continue }
            # A library that is part of .NET has the version of the runtime it ran on, such as ".NET 10.0.16".
            $versions[$library.id] = $package[0].version -eq 'runtime' ? ($run.provenance.runtime -replace ' \(.*$') : $package[0].version
        }
        $words.versions[$run.resultPath] = $versions
        # Readers compare a result with their own computer, so every run also names its kind of processor.
        $words.processors[$run.resultPath] = $run.environment.processArchitecture -eq 'Arm64' ? 'ARM' : ([string] $run.environment.processArchitecture).ToLowerInvariant()
    }
    foreach ($file in Get-BenchmarkComparisonFiles) {
        $words[($file.Id -cin $published) ? 'comparisons' : 'unpublished'][$file.Id] = $file.Data.page
    }
    foreach ($library in (Get-BenchmarkLibraryPolicy).libraries) {
        foreach ($item in $library.declare ?? @($library)) {
            $about = $item.about ?? $library.about
            if ($about) { $words.libraries[($library.declare ? $item.id : $library.name)] = [ordered]@{ about = $about; url = $item.link ?? $library.link } }
        }
    }
    [System.IO.File]::WriteAllText((Join-Path $website 'data/benchmark_wording.json'), ($words | ConvertTo-Json -Depth 12 -Compress), $utf8)
}
[pscustomobject]@{ Comparisons = $declarations.comparisons.Count; Libraries = $declarations.libraries.Count; Written = -not $Check }
