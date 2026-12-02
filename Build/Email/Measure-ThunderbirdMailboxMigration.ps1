<#
.SYNOPSIS
Measures verified PST-to-Thunderbird migration through the PowerForge runner.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $ProbeAssembly,
    [Parameter(Mandatory)]
    [string] $OutputRoot,
    [ValidateSet('Smoke', 'Baseline', 'Large')]
    [string[]] $Case = @('Baseline'),
    [ValidateRange(0, 100)]
    [int] $WarmupCount = 1,
    [ValidateRange(1, 100)]
    [int] $IterationCount = 3,
    [string] $ModulePath = 'PSPublishModule',
    [switch] $Plan
)

$ErrorActionPreference = 'Stop'
Import-Module $ModulePath -ErrorAction Stop
$probe = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ProbeAssembly)
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)
$repository = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$sourceCommit = & git -C $repository rev-parse HEAD
if ($LASTEXITCODE -ne 0) { throw 'Could not identify the OfficeIMO source commit.' }
$sourceChanges = @(& git -C $repository status --porcelain)
if ($LASTEXITCODE -ne 0) { throw 'Could not inspect the OfficeIMO source state.' }

$fixtures = Join-Path $output ('fixtures-' + [Guid]::NewGuid().ToString('N'))
if (-not $Plan) {
    if (-not [IO.File]::Exists($probe)) { throw 'Build OfficeIMO.Email.Benchmarks.Comparisons in Release first.' }
    [void] [IO.Directory]::CreateDirectory($fixtures)
}
$result = Invoke-BenchmarkSuite -Path (Join-Path $PSScriptRoot 'thunderbird-mailbox-migration.benchmark.ps1') `
    -OutputRoot $output -Case $Case -WarmupCount $WarmupCount -IterationCount $IterationCount -Plan:$Plan `
    -Variable @{ ProbeAssembly = $probe; FixtureRoot = $fixtures; SourceCommit = $sourceCommit; SourceModified = $sourceChanges.Count -ne 0 }
$result
if (-not $Plan) {
    if (@($result.Samples).Count -eq 0 -or @($result.Samples | Where-Object Status -ne 'Succeeded').Count -gt 0) {
        throw 'Migration scale evidence is incomplete. Inspect the retained benchmark outputs.'
    }
    Write-Host "Generated scale inputs and their hashes are in $fixtures"
}
