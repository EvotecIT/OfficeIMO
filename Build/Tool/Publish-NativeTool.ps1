<#
.SYNOPSIS
Adds the stand-alone officeimo programs to a published OfficeIMO release.
.DESCRIPTION
Build-Release.ps1 runs this script after it has published the libraries. It builds and signs the Windows programs in a
clean checkout of the release commit, tries the one this computer can run and adds both to the release. The "Native
command line" workflow then builds the Linux programs, tries all four on their own platforms and adds the checksums
last. A release with the checksums file is complete.

Run it again after a failure: a complete release is left alone, and signed archives already attached are kept.
-SkipSigning builds the archives of this checkout for a local trial and publishes nothing.
.EXAMPLE
./Build/Tool/Publish-NativeTool.ps1 -Tag OfficeIMO-v4.2.0
.EXAMPLE
./Build/Tool/Publish-NativeTool.ps1 -SkipSigning -Runtime win-x64
#>
[CmdletBinding(DefaultParameterSetName = 'Release')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Release')][ValidatePattern('^OfficeIMO-v[0-9]+\.[0-9]+\.[0-9]+$')][string] $Tag,
    [Parameter(Mandatory, ParameterSetName = 'Trial')][switch] $SkipSigning,
    [Parameter(ParameterSetName = 'Trial')][ValidateSet('win-x64', 'win-arm64')][string[]] $Runtime = @('win-x64', 'win-arm64'),
    # Holds the clean checkout until the archives are attached. Keep the path short.
    [Parameter(ParameterSetName = 'Release')]
    [string] $WorkRoot = $(if ($env:OFFICEIMO_TOOL_RELEASE_ROOT) { $env:OFFICEIMO_TOOL_RELEASE_ROOT } else { Join-Path ([IO.Path]::GetTempPath()) 'oimo-tool' })
)
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'The Windows programs are built on the Windows computer that holds the signing certificate.' }
$repository = 'EvotecIT/OfficeIMO'
$repositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path

function Invoke-Tool([string] $Command, [string[]] $Arguments) {
    $output = & $Command @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Command $($Arguments[0..2] -join ' ') failed with exit code $LASTEXITCODE." }
    $output
}

function Build-WindowsArchive([string] $Root, [string[]] $Runtimes, [switch] $Unsigned) {
    # 3.0.215 writes the component list and license texts.
    Import-Module PSPublishModule -MinimumVersion 3.0.215 -Force -ErrorAction Stop
    $publish = @{
        ConfigPath = Join-Path $Root 'Build/Tool/powerforge.native.json'
        Target = 'Tool.Windows'
        Runtimes = $Runtimes
        ErrorAction = 'Stop'
    }
    if ($Unsigned) { $publish.NoPublishSign = $true }
    Invoke-DotNetPublish @publish | Out-Host
    $archives = @($Runtimes | ForEach-Object { Get-Item (Join-Path $Root "Artifacts/Tool/$_/officeimo-*-$_.zip") })
    if ($archives.Count -ne $Runtimes.Count) { throw "Expected $($Runtimes.Count) archives, found $($archives.Count)." }
    $native = "win-$([Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString().ToLowerInvariant())"
    $archives | Where-Object Name -Like "*-$native.zip" | ForEach-Object {
        & (Join-Path $Root 'Build/Tool/Test-NativeTool.ps1') -Archive $_.FullName -RequireSignature:(-not $Unsigned)
    }
    $archives
}

if ($SkipSigning) { return Build-WindowsArchive $repositoryRoot $Runtime -Unsigned }

$version = $Tag.Substring('OfficeIMO-v'.Length)
$assets = @((Invoke-Tool gh @('release', 'view', $Tag, '--repo', $repository, '--json', 'assets') | ConvertFrom-Json).assets.name)
if ($assets -contains "officeimo-$version-SHA256SUMS.txt") {
    Write-Host "$Tag already has all stand-alone programs."
    return
}

$missing = @('win-x64', 'win-arm64' | Where-Object { $assets -notcontains "officeimo-$version-$_.zip" })
if ($missing) {
    Invoke-Tool git @('-C', $repositoryRoot, 'fetch', '--quiet', 'origin', 'master', '--tags') | Out-Null
    $commit = Invoke-Tool git @('-C', $repositoryRoot, 'rev-parse', '--verify', "refs/tags/$Tag^{commit}")
    Invoke-Tool git @('-C', $repositoryRoot, 'merge-base', '--is-ancestor', $commit, 'origin/master') | Out-Null
    $checkout = Join-Path $WorkRoot $commit.Substring(0, 12)
    if (-not (Test-Path -LiteralPath $checkout)) {
        Invoke-Tool git @('-C', $repositoryRoot, 'worktree', 'add', '--detach', $checkout, $commit) | Out-Null
    }
    # The release writes its version into the sources while it builds, so the tag can hold the previous one.
    $python = Get-Command python3, python -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $python) { throw 'Python is required to write the release version into the checkout.' }
    Invoke-Tool $python.Source @((Join-Path $checkout 'Build/agent_plugin_release.py'), 'stamp', $checkout, $version) | Out-Null

    $archives = Build-WindowsArchive $checkout $missing
    foreach ($archive in $archives) {
        if ($archive.Name -notlike "officeimo-$version-*") { throw "$($archive.Name) is not version $version." }
        Invoke-Tool gh @('release', 'upload', $Tag, $archive.FullName, '--repo', $repository) | Out-Null
    }
    Invoke-Tool git @('-C', $repositoryRoot, 'worktree', 'remove', '--force', $checkout) | Out-Null
}

Invoke-Tool gh @('workflow', 'run', 'native-tool.yml', '--repo', $repository, '--ref', 'master', '-f', "tag=$Tag") | Out-Null
Write-Host "GitHub builds the Linux programs, tries all four and adds them with the checksums: https://github.com/$repository/actions/workflows/native-tool.yml"
