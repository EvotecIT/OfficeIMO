# Checks the Windows files of a Studio release and prepares its WinGet and Scoop manifests. Changes nothing outside the
# workspace, which must be new for every run. The release workflow uses -AllowDraft to check a release before it is public.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('^Studio-v[0-9]+\.[0-9]+\.[0-9]+$')][string] $Tag,
    [Parameter(Mandatory)][string] $Workspace,
    [long] $ReleaseId,
    [switch] $AllowDraft
)
$ErrorActionPreference = 'Stop'
$repository = 'EvotecIT/OfficeIMO'
$version = $Tag.Substring(8)
$names = @('windows-release-manifest.json', 'windows-SHA256SUMS.txt')
foreach ($arch in 'x64', 'arm64') {
    $base = "OfficeIMO-Studio-$version-win-$arch"
    $names += "$base.msi", "$base-portable.zip"
}

function Get-StudioAssetMap {
    $json = & gh api --paginate --slurp "repos/$repository/releases?per_page=100"
    if ($LASTEXITCODE) { throw "Cannot read $Tag." }
    # Drafts have no tag yet, so GitHub only returns them in the list.
    $release = @($json | ConvertFrom-Json | ForEach-Object { $_ } | Where-Object tag_name -CEQ $Tag)
    if ($release.Count -ne 1 -or $release.prerelease -ne $false -or !$release.id -or
        (!$AllowDraft -and ($release.draft -ne $false -or !$release.published_at)) -or
        ($ReleaseId -and $release.id -ne $ReleaseId)) {
        throw 'Expected the same published stable Studio release.'
    }
    $release = $release[0]
    $map = @{ id = $release.id }
    foreach ($name in $names) {
        $asset = @($release.assets | Where-Object name -CEQ $name)
        if ($asset.Count -ne 1 -or $asset[0].state -ne 'uploaded' -or $asset[0].digest -notmatch '^sha256:[0-9a-f]{64}$') {
            throw "Missing, duplicate or unverified asset $name."
        }
        $map[$name] = $asset[0].digest
    }
    return $map
}

$expected = Get-StudioAssetMap
$ReleaseId = $expected.id
$root = (New-Item -ItemType Directory -Path $Workspace).FullName
$assets = Join-Path $root 'assets'
$patterns = foreach ($name in $names) { '--pattern'; $name }
& gh release download $Tag --repo $repository --dir $assets @patterns
if ($LASTEXITCODE) { throw 'Studio download failed.' }
foreach ($name in $names) {
    $path = Join-Path $assets $name
    if ("sha256:$((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash)" -ne $expected[$name]) {
        throw "Release digest mismatch for $name."
    }
    if ($name.EndsWith('.msi')) {
        $signature = Get-AuthenticodeSignature -LiteralPath $path
        if ($signature.Status -ne 'Valid' -or !$signature.TimeStamperCertificate -or
            $signature.SignerCertificate.GetNameInfo('SimpleName', $false) -ne 'Evotec Services sp. z o.o.') {
            throw "Expected a timestamped Evotec signature on $name."
        }
    }
}

& dotnet tool install PowerForge.Build --version 3.0.211 --tool-path "$root/tools"
if ($LASTEXITCODE) { throw 'PowerForge.Build installation failed.' }
$config = Join-Path $PSScriptRoot 'powerforge.windows-release.json'
$parameters = @('--config', $config, '--manifest', "$assets/windows-release-manifest.json",
    '--checksums', "$assets/windows-SHA256SUMS.txt", '--asset-root', $assets, '--out', "$root/catalog")
& "$root/tools/powerforge" release prepare-catalog @parameters
if ($LASTEXITCODE) { throw 'WinGet preparation failed.' }
& "$PSScriptRoot/Prepare-StudioScoop.ps1" -AssetRoot $assets -OutputPath "$root/scoop" -PowerForge "$root/tools/powerforge"
$winget = "$root/catalog/Winget/EvotecIT.OfficeIMO.Studio/$version"
$scoop = Get-Content -LiteralPath "$root/scoop/officeimo-studio.json" -Raw | ConvertFrom-Json
if ($scoop.version -cne $version -or @(Get-ChildItem -LiteralPath $winget -Filter '*.yaml' -File).Count -ne 3) {
    throw 'Generated manifests do not match the Studio release.'
}
$current = Get-StudioAssetMap
foreach ($name in $names) {
    if ($current[$name] -ne $expected[$name]) { throw "Release changed during preparation of $name." }
}
