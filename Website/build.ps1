#!/usr/bin/env pwsh
<#
.SYNOPSIS
    Builds this website with PowerForge. Use -Serve -Watch for a local preview and -CI for the strict checks.
.DESCRIPTION
    Needs a checkout of https://github.com/EvotecIT/PSPublishModule next to this repository, in EVOTEC_GITHUB_ROOT,
    or named with -PowerForgeRoot or POWERFORGE_ROOT. Build/Invoke-WebsiteBuild.ps1 there explains the other parameters.
.PARAMETER PSWriteOfficeRoot
    PowerShell/PSWriteOffice folder of another checkout to build the PowerShell pages from.
#>
[CmdletBinding()]
param(
    [switch] $Serve,
    [switch] $Watch,
    [switch] $Dev,
    [switch] $Fast,
    [switch] $NoDev,
    [switch] $NoFast,
    [int] $Port,
    [string[]] $Only = @(),
    [string[]] $Skip = @(),
    [switch] $CI,
    [switch] $SkipBuildTool,
    [string] $PowerForgeRoot = $env:POWERFORGE_ROOT,
    [string] $PSWriteOfficeRoot
)

$ErrorActionPreference = 'Stop'
if (-not $PowerForgeRoot) {
    $folders = @($env:EVOTEC_GITHUB_ROOT; for ($folder = Split-Path $PSScriptRoot; $folder; $folder = Split-Path $folder) { $folder })
    $PowerForgeRoot = $folders | Where-Object { $_ } | ForEach-Object { Join-Path $_ 'PSPublishModule' } |
        Where-Object { Test-Path -LiteralPath (Join-Path $_ 'Build/Invoke-WebsiteBuild.ps1') } | Select-Object -First 1
}
if (-not $PowerForgeRoot) { throw 'PSPublishModule was not found. Clone it next to this repository or use -PowerForgeRoot.' }

$null = $PSBoundParameters.Remove('PowerForgeRoot')
$null = $PSBoundParameters.Remove('PSWriteOfficeRoot')
$previousRoot = $env:PSWRITEOFFICE_ROOT
try {
    # scripts/Sync-PSWriteOfficeApiDocs.ps1, which the pipeline runs, reads this variable.
    if ($PSWriteOfficeRoot) { $env:PSWRITEOFFICE_ROOT = (Resolve-Path -LiteralPath $PSWriteOfficeRoot).Path }
    & (Join-Path $PowerForgeRoot 'Build/Invoke-WebsiteBuild.ps1') -WebsiteRoot $PSScriptRoot @PSBoundParameters
} finally {
    $env:PSWRITEOFFICE_ROOT = $previousRoot
}
