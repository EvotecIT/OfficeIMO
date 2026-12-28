#requires -Version 7.4
<#
.SYNOPSIS
Merges portable benchmark evidence bundles into the website's evidence catalog.
.DESCRIPTION
PowerForge verifies every incoming result against its recorded hash, evaluates it against the comparisons in
Build/Benchmarks and the standard publish policy, and keeps earlier runs of a lane in the superseded history.
Merging into the website's catalog updates the committed files of the merged lanes in Build/Benchmarks/Runs. The
other lanes stay as they are, with the package versions they ran, as long as their comparison and its cases are
still declared and publishable.
With no sources and no destination it writes a catalog of declarations only, so every comparison is listed as
not measured yet. Catalogs from earlier schemas are rejected; record fresh runs instead.
.PARAMETER SourcePath
Zero or more bundle index.json files, each with its normalized results beside it.
.PARAMETER Path
Destination catalog. Defaults to the website's evidence catalog.
.PARAMETER PowerForgeRoot
Optional PowerForge source checkout at the pinned commit, used by the shared initializer.
.PARAMETER WithdrawIneligibleLanes
Takes the website catalog's lanes out of publication when the declarations no longer allow them: a lane of a comparison that is now unpublishable keeps its run unpublished, and a lane of a comparison that
is no longer declared (renamed or removed) is dropped. Without it, such a lane stops the merge. Every withdrawn
lane is reported with its reason.
.PARAMETER DryRun
Returns the merge plan without setup, builds or filesystem writes.
.EXAMPLE
./Build/Merge-LibraryComparisonBenchmarks.ps1 -SourcePath ./artifacts/benchmark-bundles/windows/index.json, ./artifacts/benchmark-bundles/macos/index.json
.OUTPUTS
A merge plan in DryRun mode; otherwise the merged PowerForge catalog.
#>
[CmdletBinding()]
param(
    [string[]] $SourcePath = @(),
    [string] $Path = (Join-Path $PSScriptRoot '../Website/static/data/benchmarks/evidence/index.json'),
    [string] $PowerForgeRoot = $env:POWERFORGE_ROOT,
    [switch] $WithdrawIneligibleLanes,
    [switch] $DryRun
)

$ErrorActionPreference = 'Stop'
$resultPathPrefix = '/data/benchmarks/evidence'
$declarationPath = Join-Path $PSScriptRoot 'benchmark-declarations.json'
$Path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
$websiteCatalogPath = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../Website/static/data/benchmarks/evidence/index.json'))
$updatesWebsite = [System.IO.Path]::GetFullPath($Path) -eq $websiteCatalogPath
. (Join-Path $PSScriptRoot 'BenchmarkData.ps1')
if ($updatesWebsite) {
    # A stopped merge can run again with the same bundles; any other result without a run file would be lost here.
    $incomingFiles = @($SourcePath | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } |
            ForEach-Object { (Get-Content -LiteralPath $_ -Raw -Encoding UTF8 | ConvertFrom-Json -Depth 40).entries.resultSha256 })
    $lost = @(Get-BenchmarkUnrecordedResults | Where-Object { ($_.Name -split '\.')[-2] -notin $incomingFiles })
    if ($lost.Count -gt 0) { throw ($lost.Problem -join "`n") }
}
# The words of lanes that this merge replaces or withdraws may be gone already; the last step checks them again.
$null = & (Join-Path $PSScriptRoot 'Build-BenchmarkData.ps1') -Check:$DryRun -AllowUndeclaredRuns
$sources = @(
    foreach ($source in $SourcePath) {
        $resolved = (Resolve-Path -LiteralPath $source -ErrorAction Stop).ProviderPath
        if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
            throw "Source must be a bundle index file: '$resolved'."
        }
        $resolved
    }
    if ($updatesWebsite -or (Test-Path -LiteralPath $Path -PathType Leaf)) {
        $Path
    }
)
$sources = @($sources | Sort-Object -Unique)

if ($DryRun) {
    [pscustomobject]@{
        DryRun = $true
        SourcePath = @($sources)
        Path = $Path
        DeclarationPath = $declarationPath
        ResultPathPrefix = $resultPathPrefix
        DeclaredOnly = @($sources).Count -eq 0
        WithdrawIneligibleLanes = [bool] $WithdrawIneligibleLanes
        PowerForge = & (Join-Path $PSScriptRoot 'Initialize-BenchmarkPowerForge.ps1') -PowerForgeRoot $PowerForgeRoot -PlanOnly
    }
    return
}

& (Join-Path $PSScriptRoot 'Initialize-BenchmarkPowerForge.ps1') -PowerForgeRoot $PowerForgeRoot | Out-Null
. (Join-Path $PSScriptRoot 'BenchmarkEvidence.ps1')
$temporaryDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('officeimo-benchmark-merge-' + [guid]::NewGuid().ToString('N'))
try {
    if (@($sources).Count -eq 0) {
        New-Item -ItemType Directory -Path $temporaryDirectory | Out-Null
        $emptySource = Join-Path $temporaryDirectory 'index.json'
        Write-BenchmarkEvidenceResult -Path $emptySource -InputObject ([PowerForge.BenchmarkEvidenceCatalog]::new())
        $sources = @($emptySource)
    }
    $mergePath = $Path
    $withdrawn = @()
    if ($updatesWebsite) {
        $sources = @($sources | Where-Object { $_ -ne $Path })
        $incoming = @($sources | ForEach-Object { [PowerForge.BenchmarkJson]::Read[PowerForge.BenchmarkEvidenceCatalog]($_).Entries.LaneKey })
        $evaluated = Join-Path $temporaryDirectory 'destination'
        $withdrawn = @(Save-BenchmarkCatalogToEvaluate -Path $Path -DeclarationPath $declarationPath -Destination $evaluated -ReplacedLane $incoming)
        if ($withdrawn.Count -gt 0 -and -not $WithdrawIneligibleLanes) {
            throw "The declarations no longer allow $($withdrawn.Count) published lane(s). Run them again, or withdraw them with -WithdrawIneligibleLanes:`n" +
                (@($withdrawn | ForEach-Object { "$($_.LaneKey): $($_.Reason)" }) -join "`n")
        }
        foreach ($lane in $withdrawn) {
            Write-Host "Withdrawn $($lane.LaneKey): $($lane.Reason)"
        }
        $sources += Join-Path $evaluated 'index.json'
        $mergePath = Join-Path $temporaryDirectory 'merged/index.json'
    }
    New-Item -ItemType Directory -Path (Split-Path -Parent $mergePath) -Force | Out-Null
    $merged = Merge-BenchmarkEvidenceCatalog -SourcePath @($sources) -Path $mergePath -DeclarationPath $declarationPath `
        -ResultPathPrefix $resultPathPrefix -Policy ([PowerForge.BenchmarkPublishPolicy]::CreateDefault())
    if ($updatesWebsite) {
        foreach ($entry in $merged.Entries) {
            Copy-Item -LiteralPath (Join-Path (Split-Path -Parent $mergePath) $entry.ArtifactRelativePath) -Destination (Split-Path -Parent $Path)
        }
        Save-BenchmarkRuns -CatalogPath $mergePath -DroppedLane @($withdrawn | Where-Object Dropped | ForEach-Object LaneKey)
        $current = @(Get-BenchmarkRunFiles | ForEach-Object { $_.Data.entry.artifactFileName })
    } else {
        $current = @($merged.Entries | ForEach-Object { [System.IO.Path]::GetFileName([string] $_.ArtifactRelativePath) })
    }
    # The catalog folder holds only the results of its current lanes. Files of replaced runs stay in Git history and
    # in the bundles that recorded them; the superseded history keeps their dates and hashes.
    Get-ChildItem -LiteralPath (Split-Path -Parent $Path) -File -Filter '*.json' |
        Where-Object { $_.Name -match '\.[0-9a-f]{64}\.json$' -and $_.Name -notin $current } |
        Remove-Item -ErrorAction Stop
    if ($updatesWebsite) {
        $null = & (Join-Path $PSScriptRoot 'Build-BenchmarkData.ps1')
        $merged = [PowerForge.BenchmarkJson]::Read[PowerForge.BenchmarkEvidenceCatalog]($Path)
    }
    $merged
} finally {
    if (Test-Path -LiteralPath $temporaryDirectory) {
        Remove-Item -LiteralPath $temporaryDirectory -Recurse -Force -ErrorAction Stop
    }
}
