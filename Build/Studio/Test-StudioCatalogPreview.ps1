# Offline rejection tests. No downloads, tool installation or signing.
param([Parameter(Mandatory)][string] $ScratchRoot)
$ErrorActionPreference = 'Stop'
$preview = Join-Path $PSScriptRoot 'Prepare-StudioCatalogPreview.ps1'
$workspace = Join-Path $ScratchRoot ([guid]::NewGuid().ToString('N'))
function gh {
    if ($args[0] -ne 'api') { throw 'Unexpected download.' }
    $release = @{
        id = 42
        tag_name = 'Studio-v1.2.3'
        published_at = '2026-01-01'
        draft = $case -like '*draft'
        prerelease = $case -eq 'preview'
        assets = @()
    }
    $asset = @{ name = 'windows-release-manifest.json'; state = 'uploaded'; digest = 'sha256:' + ('a' * 64) }
    if ($case -eq 'duplicate') { $release.assets = @($asset, $asset) }
    if ($case -eq 'digest') { $asset.digest = ''; $release.assets = @($asset) }
    $LASTEXITCODE = 0
    Set-Variable -Name LASTEXITCODE -Scope 1 -Value 0
    ConvertTo-Json -InputObject @(, @($release)) -Depth 5
}
foreach ($case in 'draft', 'allowed draft', 'preview', 'replaced', 'missing', 'duplicate', 'digest', 'library') {
    $id = if ($case -eq 'replaced') { 43 } else { 42 }
    $tag = if ($case -eq 'library') { 'OfficeIMO-v4.0.0' } else { 'Studio-v1.2.3' }
    try {
        & $preview -Tag $tag -Workspace $workspace -ReleaseId $id -AllowDraft:($case -eq 'allowed draft')
        throw "Unexpected success for $case."
    } catch {
        if ($case -eq 'library') {
            if ($_.Exception -isnot [System.Management.Automation.ParameterBindingException]) { throw }
        } elseif ($case -in 'allowed draft', 'missing', 'duplicate', 'digest') {
            if ($_.Exception.Message -notlike 'Missing, duplicate or unverified asset windows-release-manifest.json*') { throw }
        } elseif ($_.Exception.Message -notlike 'Expected the same published stable*') { throw }
    }
}
foreach ($channel in 'store', 'all') {
    try {
        & "$PSScriptRoot/Invoke-StudioCatalog.ps1" -Channel $channel -AssetRoot $ScratchRoot -OutputPath $workspace -DeliveryReleaseId '   '
        throw 'Blank delivery ID accepted.'
    } catch { if ($_.Exception.Message -ne 'Store preparation requires DeliveryReleaseId.') { throw } }
}
function powerforge {
    Set-Variable -Name LASTEXITCODE -Scope 1 -Value 0
    $args
}
foreach ($action in 'Prepare', 'Submit') {
    $forwarded = & "$PSScriptRoot/Invoke-StudioCatalog.ps1" -Action $action -Channel WinGet -AssetRoot $ScratchRoot -OutputPath $workspace -DeliveryReleaseId '   '
    if ($forwarded[0] -cne 'release' -or $forwarded[1] -cne 'catalog' -or $forwarded[2] -cne $action.ToLowerInvariant()) {
        throw "Unexpected catalog subcommand for $action."
    }
    foreach ($option in '--manifest', '--checksums', '--asset-root') {
        if (($forwarded -contains $option) -ne ($action -eq 'Prepare')) {
            throw "Unexpected $option handling for $action."
        }
    }
    $index = [array]::IndexOf($forwarded, '--channel')
    if ($index -lt 0 -or $forwarded[$index + 1] -cne 'winget' -or $forwarded -contains '--delivery-release') {
        throw "Unexpected WinGet arguments for $action."
    }
}
function OldPowerForge {
    if ($args[0] -ne '--version') { throw 'Unsupported release command invoked.' }
    Set-Variable -Name LASTEXITCODE -Scope 1 -Value 0
    '3.0.189'
}
try {
    & "$PSScriptRoot/Prepare-StudioScoop.ps1" -AssetRoot $ScratchRoot -OutputPath $workspace -PowerForge OldPowerForge
    throw 'Old CLI accepted.'
} catch { if ($_.Exception.Message -notlike 'Scoop preparation requires stable*') { throw } }
if (Test-Path -LiteralPath $workspace) { throw 'Unexpected output.' }
'Studio preview rejection tests passed.'
