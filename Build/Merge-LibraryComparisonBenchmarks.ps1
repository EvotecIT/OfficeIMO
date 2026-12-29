#requires -Version 7.4
<#
.SYNOPSIS
Merges portable benchmark evidence bundles into the website's evidence catalog.
.DESCRIPTION
PowerForge verifies every normalized result against its recorded hash, re-evaluates every lane against
the comparisons in Build/Benchmarks and the standard publish policy, and keeps earlier runs of a lane in the
superseded history. Merging into the website's catalog also updates the committed file of each lane in
Build/Benchmarks/Runs. The destination is also an input, so merging one platform's bundle keeps the other lanes.
Results already in the website's catalog stay published when a compared library's declared version has changed since
they ran; new results must have run the declared versions.
With no sources and no destination it writes a catalog of declarations only, so every comparison is listed as
not measured yet. Catalogs from earlier schemas are rejected; record fresh runs instead.
.PARAMETER SourcePath
Zero or more bundle index.json files, each with its normalized results beside it.
.PARAMETER Path
Destination catalog. Defaults to the website's evidence catalog.
.PARAMETER PowerForgeRoot
Optional PowerForge source checkout at the pinned commit, used by the shared initializer.
.PARAMETER WithdrawIneligibleLanes
Before merging, takes the destination catalog's lanes out of publication when the declarations no longer allow
them: a lane of a comparison that is now unpublishable keeps its run unpublished, and a lane of a comparison that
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
$null = & (Join-Path $PSScriptRoot 'Build-BenchmarkData.ps1') -Check:$DryRun -AllowUndeclaredRuns:$WithdrawIneligibleLanes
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
. (Join-Path $PSScriptRoot 'BenchmarkData.ps1')
$withdrawnSource = $null
$temporaryDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('officeimo-benchmark-merge-' + [guid]::NewGuid().ToString('N'))
try {
    if (@($sources).Count -eq 0) {
        New-Item -ItemType Directory -Path $temporaryDirectory | Out-Null
        $emptySource = Join-Path $temporaryDirectory 'index.json'
        Write-BenchmarkEvidenceResult -Path $emptySource -InputObject ([PowerForge.BenchmarkEvidenceCatalog]::new())
        $sources = @($emptySource)
    }
    if ($WithdrawIneligibleLanes -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
        $withdrawnSource = Join-Path $temporaryDirectory 'destination'
        $withdrawn = @(Save-BenchmarkCatalogWithoutIneligibleLanes -Path $Path -DeclarationPath $declarationPath `
                -Destination $withdrawnSource)
        foreach ($lane in $withdrawn) {
            Write-Host "Withdrawn $($lane.LaneKey): $($lane.Reason)"
        }
        $sources = @($sources | Where-Object { $_ -ne $Path }) + @(Join-Path $withdrawnSource 'index.json')
    }
    $held = @{}
    if ($updatesWebsite) {
        # The website's catalog keeps results measured with an earlier version of a compared library.
        $websiteSource = if ($withdrawnSource) { Join-Path $withdrawnSource 'index.json' } else { $Path }
        $recordedSource = Join-Path $temporaryDirectory 'recorded'
        $held = Save-BenchmarkCatalogForMerge -Path $websiteSource -DeclarationPath $declarationPath -Destination $recordedSource
        $sources = @($sources | Where-Object { $_ -ne $websiteSource }) + @(Join-Path $recordedSource 'index.json')
    }
    New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force | Out-Null
    $merged = Merge-BenchmarkEvidenceCatalog -SourcePath @($sources) -Path $Path -DeclarationPath $declarationPath `
        -ResultPathPrefix $resultPathPrefix -Policy ([PowerForge.BenchmarkPublishPolicy]::CreateDefault())
    if ($updatesWebsite) {
        Restore-BenchmarkRecordedLanes -Catalog $merged -Held $held
        Write-BenchmarkEvidenceResult -Path $Path -InputObject $merged
        Save-BenchmarkRuns -CatalogPath $Path
        $null = & (Join-Path $PSScriptRoot 'Build-BenchmarkData.ps1')
    }
    # The catalog folder holds only the results of its current lanes. Files of replaced runs stay in Git history and
    # in the bundles that recorded them; the superseded history keeps their dates and hashes.
    $catalogDirectory = Split-Path -Parent $Path
    $current = @($merged.Entries | ForEach-Object { [System.IO.Path]::GetFileName([string] $_.ArtifactRelativePath) })
    Get-ChildItem -LiteralPath $catalogDirectory -File -Filter '*.json' |
        Where-Object { $_.Name -match '\.[0-9a-f]{64}\.json$' -and $_.Name -notin $current } |
        Remove-Item -ErrorAction Stop
    $merged
} finally {
    if (Test-Path -LiteralPath $temporaryDirectory) {
        Remove-Item -LiteralPath $temporaryDirectory -Recurse -ErrorAction Stop
    }
}
