<#
.SYNOPSIS
Prepares a Scoop manifest from downloaded Studio release archives.
.DESCRIPTION
PowerForge verifies the release manifest, checksums and portable ZIPs. This does not build, sign, reserve a version or publish.
.PARAMETER AssetRoot
Directory containing the Windows release manifest, checksums, and both portable ZIPs.
.PARAMETER OutputPath
New directory for the generated Scoop manifest.
.EXAMPLE
./Build/Studio/Prepare-StudioScoop.ps1 -AssetRoot ./Artifacts/Studio/Downloads -OutputPath ./Artifacts/Studio/Scoop
#>
param(
    [Parameter(Mandatory)][string] $AssetRoot,
    [Parameter(Mandatory)][string] $OutputPath,
    [string] $PowerForge = 'powerforge'
)

$ErrorActionPreference = 'Stop'
$toolVersion = & $PowerForge --version
if ($LASTEXITCODE -or $toolVersion -notmatch '^(\d+\.\d+\.\d+)(?:\+.*)?$' -or [version]$Matches[1] -lt [version]'3.0.191') {
    throw 'Scoop preparation requires stable PowerForge.Build 3.0.191 or later.'
}
& $PowerForge release prepare-scoop --config (Join-Path $PSScriptRoot 'powerforge.windows-release.json') `
    --manifest (Join-Path $AssetRoot 'windows-release-manifest.json') `
    --checksums (Join-Path $AssetRoot 'windows-SHA256SUMS.txt') --asset-root $AssetRoot --out $OutputPath
if ($LASTEXITCODE -ne 0) { throw 'Scoop manifest preparation failed. Inspect the PowerForge error before retrying.' }
