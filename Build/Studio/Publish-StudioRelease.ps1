<#
.SYNOPSIS
Releases Studio for Windows and Linux from the commit of an OfficeIMO release.
.DESCRIPTION
Build-Release.ps1 runs this script after it has published the libraries. It builds and signs the Windows packages
in a clean checkout of the release commit and drafts the Studio-v<version> release. The "Release Studio" workflow
then builds the Linux packages, checks installing, starting, upgrading and removing on both systems and publishes
the draft. Afterwards the script puts the installers on Control, lets the workflow finish the website, WinGet and
Microsoft Store, and requests a TestFlight build of the Apple apps.

Run it again after a failure: finished parts are skipped, and a release drafted for the same commit is not built
twice. -Plan changes nothing.
.EXAMPLE
./Build/Studio/Publish-StudioRelease.ps1 -Source OfficeIMO-v4.0.2
.EXAMPLE
./Build/Studio/Publish-StudioRelease.ps1 -Source origin/master -Plan
#>
[CmdletBinding()]
param(
    # The library release tag. A later commit on master releases a Studio fix between library releases.
    [Parameter(Mandatory)][ValidatePattern('^(OfficeIMO-v[0-9]+\.[0-9]+\.[0-9]+|origin/master|[0-9a-f]{40})$')][string] $Source,
    # Holds the clean checkout until the release is complete. Keep the path short.
    [string] $WorkRoot = $(if ($env:OFFICEIMO_STUDIO_RELEASE_ROOT) { $env:OFFICEIMO_STUDIO_RELEASE_ROOT } else { Join-Path ([IO.Path]::GetTempPath()) 'oimo-studio' }),
    # A checkout of the Control tools, and the protected profile to use. Without it the Microsoft Store step waits.
    [string] $ControlRoot = $env:OFFICEIMO_CONTROL_ROOT,
    [string] $ControlProfile = $(if ($env:OFFICEIMO_CONTROL_PROFILE) { $env:OFFICEIMO_CONTROL_PROFILE } else { 'officeimo-studio' }),
    [switch] $Plan
)
$ErrorActionPreference = 'Stop'
$repository = 'EvotecIT/OfficeIMO'
$workflow = 'studio-release.yml'
$repositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path

function Invoke-Tool([string] $Command, [string[]] $Arguments) {
    $output = & $Command @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Command $($Arguments[0..3] -join ' ') failed with exit code $LASTEXITCODE." }
    $output
}

function Find-StudioRelease([string] $Commit) {
    Invoke-Tool gh @('api', '--paginate', '--slurp', "repos/$repository/releases?per_page=100") | ConvertFrom-Json |
        ForEach-Object { $_ } |
        Where-Object { $_.tag_name -cmatch '^Studio-v[0-9]+\.[0-9]+\.[0-9]+$' -and $_.target_commitish -eq $Commit } |
        Sort-Object { [version] $_.tag_name.Substring(8) } | Select-Object -Last 1
}

function Start-StudioWorkflow([string] $Tag, [switch] $Wait) {
    $started = [DateTimeOffset]::UtcNow.AddSeconds(-30)
    Invoke-Tool gh @('workflow', 'run', $workflow, '--repo', $repository, '--ref', 'master', '-f', "tag=$Tag") | Out-Host
    if (-not $Wait) { return }
    for ($attempt = 0; $attempt -lt 24; $attempt++) {
        Start-Sleep -Seconds 5
        $run = Invoke-Tool gh @('run', 'list', '--repo', $repository, '--workflow', $workflow, '--event', 'workflow_dispatch',
            '--limit', '20', '--json', 'databaseId,displayTitle,createdAt,url') | ConvertFrom-Json |
            Where-Object { $_.displayTitle -ceq "Release $Tag" -and [DateTimeOffset] $_.createdAt -ge $started } | Select-Object -First 1
        if ($run) { break }
    }
    if (-not $run) { throw "The workflow for $Tag did not start." }
    Write-Host "Waiting for the Linux build and the installation checks: $($run.url)"
    & gh run watch $run.databaseId --repo $repository --interval 60 --exit-status | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "The checks of $Tag failed: $($run.url)" }
}

Invoke-Tool git @('-C', $repositoryRoot, 'fetch', '--quiet', 'origin', 'master', '--tags') | Out-Null
$commit = Invoke-Tool git @('-C', $repositoryRoot, 'rev-parse', '--verify', "$Source^{commit}")
Invoke-Tool git @('-C', $repositoryRoot, 'merge-base', '--is-ancestor', $commit, 'origin/master') | Out-Null
$release = Find-StudioRelease $commit

if ($Plan) {
    $planned = if ($release) { $release.tag_name.Substring(8) } else {
        @((& "$PSScriptRoot/Build-StudioWindowsRelease.ps1" -Plan).DotNetToolPlan.MsiVersions.Values.Version)[0]
    }
    return [pscustomobject]@{
        Source = $Source
        Commit = $commit
        Version = $planned
        Existing = if (-not $release) { 'none' } elseif ($release.draft) { 'draft' } else { 'published' }
        Control = if ($ControlRoot) { $ControlRoot } else { 'not set up' }
    }
}

if (-not $IsWindows) { throw 'Studio is released on the Windows computer that holds the signing certificate.' }
$checkout = Join-Path $WorkRoot $commit.Substring(0, 12)
if (-not $release) {
    if (-not (Test-Path -LiteralPath $checkout)) {
        Invoke-Tool git @('-C', $repositoryRoot, 'worktree', 'add', '--detach', $checkout, $commit) | Out-Null
    }
    & (Join-Path $checkout 'Build/Studio/Build-StudioWindowsRelease.ps1') -Publish | Out-Host
    $release = Find-StudioRelease $commit
    if (-not $release) { throw "GitHub has no Studio release for commit $commit after the build." }
}
$tag = $release.tag_name
$version = $tag.Substring(8)
Write-Host "Studio $version comes from $Source ($($commit.Substring(0, 12)))."

if ($release.draft) { Start-StudioWorkflow $tag -Wait }

# Nothing below holds back the published release. The Studio channels issue reports what stays open.
$incomplete = @()
if (-not $ControlRoot) {
    $incomplete += 'Control is not set up on this computer, so the Microsoft Store step waits. See "One-time setup" in Build/Studio/README.md.'
} else {
    try {
        & "$PSScriptRoot/Publish-StudioControlRelease.ps1" -ProjectRoot $checkout -Version $version -SourceRevision $commit `
            -ControlRoot $ControlRoot -ProfileName $ControlProfile
    } catch { $incomplete += "Control: $($_.Exception.Message)" }
}
# The first run published the release. This one sees the Control address and finishes the website and the stores.
try { Start-StudioWorkflow $tag } catch { $incomplete += "Website and stores: $($_.Exception.Message)" }

# The TestFlight worker accepts requests from people with write access only, so this can't move to a workflow.
try {
    $requests = Invoke-Tool gh @('run', 'list', '--repo', $repository, '--workflow', 'testflight.yml', '--status', 'success',
        '--limit', '50', '--json', 'createdAt,displayTitle') | ConvertFrom-Json |
        Where-Object displayTitle -CEQ 'TestFlight: Build now'
    $published = [DateTimeOffset] (Find-StudioRelease $commit).published_at
    if (-not ($requests | Where-Object { [DateTimeOffset] $_.createdAt -ge $published })) {
        Invoke-Tool gh @('workflow', 'run', 'testflight.yml', '--repo', $repository, '--ref', 'master', '-f', 'operation=Build now') | Out-Host
    }
} catch { $incomplete += "TestFlight: $($_.Exception.Message)" }

if ($incomplete.Count -gt 0) {
    $incomplete | ForEach-Object { Write-Warning $_ }
    Write-Warning "Studio $version is published, but not everywhere. Run this again: ./Build/Studio/Publish-StudioRelease.ps1 -Source $Source"
    return
}
if (Test-Path -LiteralPath $checkout) {
    Invoke-Tool git @('-C', $repositoryRoot, 'worktree', 'remove', '--force', $checkout) | Out-Null
}
Write-Host "Studio $version is published."
