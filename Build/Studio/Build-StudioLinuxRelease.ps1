<#
.SYNOPSIS
Builds the Debian packages and portable archives of Studio for Linux with the version of the Windows release.
.DESCRIPTION
PowerForge reads a Debian package's version from the configuration. This script writes that version into copies of
the configuration under Artifacts, so the checkout stays clean. Building needs Linux with dpkg-deb.
Nothing is published; the Studio release workflow attaches the result.
#>
param(
    [Parameter(Mandatory)][ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+$')][string] $ReleaseVersion,
    [switch] $Validate,
    [switch] $Plan
)

$ErrorActionPreference = 'Stop'
$repositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$previousNuGetPackages = $env:NUGET_PACKAGES
$env:NUGET_PACKAGES = Join-Path $repositoryRoot '.nuget/packages'

try {
    $configRoot = Join-Path $repositoryRoot 'Artifacts/Studio/LinuxConfig'
    New-Item -ItemType Directory -Path $configRoot -Force | Out-Null
    $publish = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'powerforge.dotnetpublish.json') -Raw | ConvertFrom-Json
    $publish.DotNet.ProjectRoot = $repositoryRoot
    @($publish.Installers | Where-Object Kind -EQ 'Debian').ForEach({ $_.Debian.Version = $ReleaseVersion })
    $publish | ConvertTo-Json -Depth 32 | Set-Content -LiteralPath (Join-Path $configRoot 'powerforge.dotnetpublish.json') -Encoding utf8NoBOM
    $release = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'powerforge.linux-release.json') -Raw | ConvertFrom-Json
    $output = Join-Path $repositoryRoot 'Artifacts/Studio/LinuxRelease'
    $release.Outputs.ManifestJsonPath = Join-Path $output 'linux-release-manifest.json'
    $release.Outputs.ChecksumsPath = Join-Path $output 'linux-SHA256SUMS.txt'
    $release.Outputs.Staging.RootPath = $output
    $release | ConvertTo-Json -Depth 32 | Set-Content -LiteralPath (Join-Path $configRoot 'powerforge.linux-release.json') -Encoding utf8NoBOM

    $parameters = @{
        ConfigPath = Join-Path $configRoot 'powerforge.linux-release.json'
        ToolsOnly = $true
        Target = @('Studio.Linux')
        Runtimes = @('linux-x64', 'linux-arm64')
        ReleaseVersion = $ReleaseVersion
        ExitCode = $true
        ErrorAction = 'Stop'
    }
    if ($Validate) { $parameters.Validate = $true }
    if ($Plan) { $parameters.Plan = $true }

    Import-Module PSPublishModule -MinimumVersion 3.0.152 -Force -ErrorAction Stop
    Push-Location $repositoryRoot -ErrorAction Stop
    try {
        Invoke-PowerForgeRelease @parameters
    } finally {
        Pop-Location
    }
} finally {
    $env:NUGET_PACKAGES = $previousNuGetPackages
}
