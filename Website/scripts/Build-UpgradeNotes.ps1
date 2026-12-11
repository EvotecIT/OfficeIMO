#Requires -Version 7.0
<#
.SYNOPSIS
Builds the data for the Upgrading page from the API map.

.DESCRIPTION
Reads every version in Build/ApiMap: the 3.6 map (csharp/*.json and powershell/*.json) and each
later version folder (release.json and its area files). Writes data/upgrade_notes.json with the
entries rendered to HTML, their package and kind for the page filters, and links from new API names
to their /api/ pages through data/xrefmap.json. The output is generated at build time and is not
committed.
#>
[CmdletBinding()]
param(
    [string] $SiteRoot = (Split-Path -Parent $PSScriptRoot),
    [string] $MapDirectory = (Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Build/ApiMap'),
    [string] $OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'data/upgrade_notes.json')
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$repositoryUrl = 'https://github.com/EvotecIT/OfficeIMO/blob/master'
$actionLabels = [ordered]@{
    remove         = 'Removed'
    rename         = 'Renamed'
    merge          = 'Merged'
    move           = 'Moved'
    seal           = 'Sealed'
    readonly       = 'Read-only'
    property       = 'Now a property'
    internalize    = 'Internal'
    parameter      = 'Now a parameter'
    'cross-format' = 'Cross-format command'
    change         = 'Changed'
    behavior       = 'Behaviour'
    package        = 'Package'
    framework      = 'Target framework'
}

function Get-Optional([object] $Object, [string] $Name) {
    if ($null -eq $Object) { return $null }
    $property = $Object.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}
function ConvertTo-Html([string] $Markdown) {
    if ([string]::IsNullOrWhiteSpace($Markdown)) { return '' }
    # Repository-relative links point at GitHub; the page has no copy of those files.
    $Markdown = [regex]::Replace($Markdown, '\]\((?!https?:|#|mailto:)(?:\.\./)*([^)\s]+)\)', { param($m) "]($repositoryUrl/$($m.Groups[1].Value))" })
    (ConvertFrom-Markdown -InputObject $Markdown).Html.Trim()
}
function ConvertTo-Code([string] $Text) { [System.Net.WebUtility]::HtmlEncode($Text) }

# API names to /api/ links: exact names and aliases first, then a member name that only one type has.
$xrefPath = Join-Path $SiteRoot 'data/xrefmap.json'
$hrefs = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::Ordinal)
$members = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.HashSet[string]]]::new([System.StringComparer]::Ordinal)
if (Test-Path -LiteralPath $xrefPath) {
    foreach ($reference in (Get-Content -LiteralPath $xrefPath -Raw | ConvertFrom-Json -Depth 8).references) {
        $names = @($reference.name) + @(Get-Optional $reference 'aliases')
        foreach ($name in $names) { if ($name -and -not $hrefs.ContainsKey($name)) { $hrefs[$name] = $reference.href } }
        if ($reference.uid -like 'T:*') {
            $typeName = ($reference.uid.Substring(2) -split '`')[0]
            foreach ($name in $typeName, ($typeName -split '\.')[-1]) { if (-not $hrefs.ContainsKey($name)) { $hrefs[$name] = $reference.href } }
        }
        $dot = $reference.name.LastIndexOf('.')
        if ($dot -gt 0 -and $reference.name -notmatch '[:(]') {
            $member = $reference.name.Substring($dot + 1)
            if (-not $members.ContainsKey($member)) { $members[$member] = [System.Collections.Generic.HashSet[string]]::new() }
            [void]$members[$member].Add($reference.href)
        }
    }
} else {
    Write-Warning "No $xrefPath; API names are shown without links."
}
function Get-ApiLink([string] $Name) {
    $plain = ($Name -replace '\(.*$', '' -replace '<[^<>]*>', '').Trim()
    $plain = $plain -replace '^global::', ''
    $href = $null
    if ($hrefs.TryGetValue($plain, [ref]$href)) { return $href }
    if ($plain -notmatch '[.\-]' -and $members.ContainsKey($plain) -and $members[$plain].Count -eq 1) { return @($members[$plain])[0] }
    return $null
}
function New-ApiList([object[]] $Names, [switch] $Link) {
    @(foreach ($name in @($Names | Where-Object { $_ })) {
            [ordered]@{ name = [string]$name; href = if ($Link) { Get-ApiLink $name } else { $null } }
        })
}

$versions = [System.Collections.Generic.List[object]]::new()

# Later versions: one folder each, newest last in reading order.
$versionFolders = @(Get-ChildItem -LiteralPath $MapDirectory -Directory | Where-Object { $_.Name -match '^\d+\.\d+$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'release.json')) } |
        Sort-Object { [version]$_.Name })
foreach ($folder in $versionFolders) {
    $release = Get-Content -LiteralPath (Join-Path $folder.FullName 'release.json') -Raw | ConvertFrom-Json -Depth 8
    $areas = foreach ($id in @($release.files)) {
        $area = Get-Content -LiteralPath (Join-Path $folder.FullName "$id.json") -Raw | ConvertFrom-Json -Depth 12
        $packages = @($area.packages)
        # A group introduction holds instructions for every entry in the group. The first entry of the
        # group carries it; the page shows it while any entry of the group is shown.
        $groupIntros = @{}
        $introShown = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($group in @(Get-Optional $area 'groups' | Where-Object { $_ })) {
            $intro = Get-Optional $group 'intro'
            if ($intro) { $groupIntros[[string]$group.title] = ConvertTo-Html $intro }
        }
        [ordered]@{
            id         = $area.id
            title      = $area.title
            packages   = if ($packages -contains '*') { 'every package' } else { $packages -join ', ' }
            intro_html = ConvertTo-Html (Get-Optional $area 'intro')
            entries    = @(foreach ($entry in @($area.entries)) {
                    $example = Get-Optional $entry 'example'
                    $groupName = [string](Get-Optional $entry 'group')
                    $hasIntro = $groupIntros.ContainsKey($groupName)
                    $firstInGroup = $hasIntro -and -not $introShown.Contains($groupName)
                    if ($firstInGroup) { [void]$introShown.Add($groupName) }
                    [ordered]@{
                        group        = if ($hasIntro) { "$($area.id)-" + ($groupName.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-') } else { '' }
                        group_title  = if ($firstInGroup) { $groupName } else { $null }
                        group_html   = if ($firstInGroup) { $groupIntros[$groupName] } else { $null }
                        id           = "v$($release.version -replace '\.', '-')-$($area.id)-$($entry.id)"
                        title_html   = (ConvertTo-Html $entry.title) -replace '^<p>(.*)</p>$', '$1'
                        action       = $entry.action
                        action_label = $actionLabels[$entry.action]
                        packages     = if ($packages -contains '*') { '*' } else { ($packages -join ' ') }
                        body_html    = ConvertTo-Html $entry.replacement
                        old          = @(New-ApiList (Get-Optional $entry 'old'))
                        new          = @(New-ApiList (Get-Optional $entry 'new') -Link)
                        language     = if ($example) { $example.language } else { $null }
                        before_html  = if ($example) { ConvertTo-Code $example.before } else { $null }
                        after_html   = if ($example) { ConvertTo-Code $example.after } else { $null }
                    }
                })
        }
    }
    $versions.Add([ordered]@{
            version    = $release.version
            title      = $release.title
            baseline   = $release.baseline
            intro_html = ConvertTo-Html $release.intro
            doc_url    = "$repositoryUrl/Docs/Migration/$($release.version)/README.md"
            areas      = @($areas)
        })
}

# 3.6: the original map, one area per C# package and per PowerShell area.
$csAreas = foreach ($file in Get-ChildItem -LiteralPath (Join-Path $MapDirectory 'csharp') -Filter '*.json' | Sort-Object Name) {
    $data = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json -Depth 20
    $package = [string](Get-Optional $data 'package'); if (-not $package) { $package = $file.BaseName }
    $index = 0
    $entries = @(foreach ($change in @(Get-Optional $data 'changes' | Where-Object { $_ })) {
            $index++
            if ($change.action -eq 'keep') { continue }
            $body = @(
                Get-Optional $change 'replacement'
                Get-Optional $change 'reason'
            ) | Where-Object { $_ }
            [ordered]@{
                id           = "v3-6-$($file.BaseName.ToLowerInvariant() -replace '[^a-z0-9]+', '-')-$index"
                title_html   = '<code>' + (ConvertTo-Code $change.old) + '</code>'
                action       = $change.action
                action_label = $actionLabels[$change.action]
                packages     = $package
                body_html    = ConvertTo-Html ($body -join ' ')
                old          = @(New-ApiList @($change.old))
                new          = @(New-ApiList @(Get-Optional $change 'new') -Link)
                language     = $null
                before_html  = $null
                after_html   = $null
            }
        })
    if ($entries.Count) { [ordered]@{ id = $file.BaseName.ToLowerInvariant(); title = $package; packages = $package; entries = $entries } }
}
$psAreas = foreach ($file in Get-ChildItem -LiteralPath (Join-Path $MapDirectory 'powershell') -Filter '*.json' | Sort-Object Name) {
    $data = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json -Depth 20
    $index = 0
    $entries = @(foreach ($entry in @($data.map)) {
            $index++
            if ($entry.action -eq 'keep') { continue }
            $parameters = Get-Optional $entry 'parameters'
            $body = @(
                if (Get-Optional $entry 'new') { 'Use `' + $entry.new + '`' + $(if (Get-Optional $entry 'parameterSet') { " (parameter set $($entry.parameterSet))" }) + '.' }
                if ($parameters) { 'Parameters: ' + (($parameters.PSObject.Properties | ForEach-Object { '`-' + $_.Name + '` → `' + $(if ($_.Value) { '-' + $_.Value } else { 'removed' }) + '`' }) -join ', ') + '.' }
                if (Get-Optional $entry 'hint') { 'For example: `' + $entry.hint + '`.' }
                Get-Optional $entry 'reason'
            ) | Where-Object { $_ }
            [ordered]@{
                id           = "v3-6-powershell-$($file.BaseName)-$index"
                title_html   = '<code>' + (ConvertTo-Code $entry.old) + '</code>'
                action       = $entry.action
                action_label = $actionLabels[$entry.action]
                packages     = 'PSWriteOffice'
                body_html    = ConvertTo-Html ($body -join ' ')
                old          = @(New-ApiList @($entry.old))
                new          = @(New-ApiList @(Get-Optional $entry 'new') -Link)
                language     = $null
                before_html  = $null
                after_html   = $null
            }
        })
    if ($entries.Count) { [ordered]@{ id = "powershell-$($file.BaseName)"; title = "PSWriteOffice: $($file.BaseName)"; packages = 'PSWriteOffice'; entries = $entries } }
}
$versions.Insert(0, [ordered]@{
        version    = '3.6'
        title      = 'OfficeIMO and PSWriteOffice 3.6'
        baseline   = '3.5'
        intro_html = ConvertTo-Html 'OfficeIMO 3.6 and PSWriteOffice 3.6 redesigned the public API in both languages. The [3.6 guide](Docs/Migration/3.6.md) explains the rules behind these changes and lists the behaviour notes that came with later 3.6 releases.'
        doc_url    = "$repositoryUrl/Docs/Migration/3.6.md"
        areas      = @(@($csAreas) + @($psAreas))
    })

foreach ($version in $versions) {
    foreach ($area in $version.areas) {
        foreach ($entry in $area.entries) {
            if (-not $entry.action_label) { throw "Version $($version.version), $($area.id): unknown action '$($entry.action)'." }
        }
    }
}

$allEntries = @($versions | ForEach-Object { $_.areas } | ForEach-Object { $_.entries })
$packageNames = @($allEntries | ForEach-Object { $_.packages -split ' ' } | Where-Object { $_ -and $_ -ne '*' } | Sort-Object -Unique)
$usedActions = @($allEntries | ForEach-Object action | Sort-Object -Unique)
$result = [ordered]@{
    versions = @($versions)
    earlier  = [ordered]@{
        title = '3.5 and earlier'
        url   = "$repositoryUrl/Docs/Migration/3.5-and-earlier.md"
    }
    packages = $packageNames
    actions  = @(foreach ($key in $actionLabels.Keys) { if ($key -in $usedActions) { [ordered]@{ id = $key; label = $actionLabels[$key] } } })
    entries  = $allEntries.Count
}
$directory = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
[System.IO.File]::WriteAllText($OutputPath, ($result | ConvertTo-Json -Depth 12 -Compress), [System.Text.UTF8Encoding]::new($false))
[pscustomobject]@{ Path = $OutputPath; Versions = $versions.Count; Entries = $allEntries.Count }
