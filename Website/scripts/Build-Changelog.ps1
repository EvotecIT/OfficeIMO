#Requires -Version 7.0
<#
.SYNOPSIS
Builds the data for the Changelog page from Build/Changes.

.DESCRIPTION
Reads every release file in Build/Changes and the unreleased changes, newest release first, and
writes data/changelog.json with the descriptions rendered to HTML and the package and kind lists
for the page filters. The output is generated at build time and is not committed.
#>
[CmdletBinding()]
param(
    [string] $ChangesDirectory = (Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Build/Changes'),
    [string] $OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'data/changelog.json')
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$repositoryUrl = 'https://github.com/EvotecIT/OfficeIMO'
$kinds = [ordered]@{ added = 'Added'; changed = 'Changed'; fixed = 'Fixed'; performance = 'Performance'; removed = 'Removed' }

function Get-Optional([object] $Object, [string] $Name) {
    $property = $Object.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}
# Pads every number so that 4.0.10 sorts after 4.0.9 and the older date-stamped names still sort.
function Get-VersionKey([string] $Version) {
    [regex]::Replace($Version, '\d+', { param($match) $match.Value.PadLeft(10, '0') })
}
function ConvertTo-Html([string] $Markdown) {
    if ([string]::IsNullOrWhiteSpace($Markdown)) { return '' }
    (ConvertFrom-Markdown -InputObject $Markdown).Html.Trim()
}
function ConvertTo-Change([object] $Change) {
    $pr = Get-Optional $Change 'pr'
    [ordered]@{
        kind       = $Change.kind
        kind_label = $kinds[$Change.kind]
        packages   = (@($Change.packages) -join '|')
        package_list = (@($Change.packages) -join ', ')
        html       = (ConvertTo-Html $Change.description) -replace '^<p>(.*)</p>$', '$1'
        pr         = $pr
        pr_url     = if ($pr) { "$repositoryUrl/pull/$pr" } else { $null }
    }
}

$releases = @(Get-ChildItem -LiteralPath $ChangesDirectory -Filter '*.json' -File | Where-Object Name -ne 'changes.schema.json' | ForEach-Object {
        $data = Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json -Depth 10
        $tag = Get-Optional $data 'tag'
        [ordered]@{
            version      = $data.version
            date         = $data.date
            id           = 'v' + ($data.version -replace '[^0-9A-Za-z]+', '-')
            url          = if ($tag) { "$repositoryUrl/releases/tag/$tag" } else { $null }
            summary_html = ConvertTo-Html (Get-Optional $data 'summary')
            changes      = @(@($data.changes) | ForEach-Object { ConvertTo-Change $_ })
        }
    } | Sort-Object { $_.date }, { Get-VersionKey $_.version } -Descending)

$unreleasedDirectory = Join-Path $ChangesDirectory 'unreleased'
$unreleased = @(if (Test-Path -LiteralPath $unreleasedDirectory) {
        Get-ChildItem -LiteralPath $unreleasedDirectory -Filter '*.json' -File | Sort-Object Name | ForEach-Object { ConvertTo-Change (Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json -Depth 10) }
    })
if ($unreleased.Count) {
    $releases = @([ordered]@{ version = 'Unreleased'; date = ''; id = 'unreleased'; url = $null; summary_html = ''; changes = $unreleased }) + $releases
}

$allChanges = @($releases | ForEach-Object { $_.changes })
$result = [ordered]@{
    releases = $releases
    packages = @($allChanges | ForEach-Object { $_.packages -split '\|' } | Where-Object { $_ } | Sort-Object -Unique)
    kinds    = @(foreach ($key in $kinds.Keys) { [ordered]@{ id = $key; label = $kinds[$key] } })
    changes  = $allChanges.Count
}
$directory = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
[System.IO.File]::WriteAllText($OutputPath, ($result | ConvertTo-Json -Depth 8 -Compress), [System.Text.UTF8Encoding]::new($false))
[pscustomobject]@{ Path = $OutputPath; Releases = $releases.Count; Changes = $allChanges.Count }
