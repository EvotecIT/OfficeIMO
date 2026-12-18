#Requires -Version 7.0
<#
.SYNOPSIS
Builds the data for the Releases pages: the changelog (/changelog/) and the upgrade guide (/upgrading/).

.DESCRIPTION
Reads the change files in Build/Changes and the upgrade notes in Build/ApiMap: the 3.6 map
(csharp/*.json and powershell/*.json) and each later version folder (release.json and its area
files). Writes data/releases.json with both views: releases newest first, with their changes,
breaking changes and links into the upgrade guide, and the upgrade notes by version, with links
back to their release and from new API names to their /api/ pages through data/xrefmap.json.
The output is generated at build time and is not committed.
#>
[CmdletBinding()]
param(
    [string] $SiteRoot = (Split-Path -Parent $PSScriptRoot),
    [string] $MapDirectory = (Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Build/ApiMap'),
    [string] $ChangesDirectory = (Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Build/Changes'),
    [string] $OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'data/releases.json')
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
                        renames      = @(foreach ($rename in @(Get-Optional $entry 'renames' | Where-Object { $_ })) {
                                [ordered]@{
                                    old       = ConvertTo-Code $rename.old
                                    new       = ConvertTo-Code $rename.new
                                    new_code  = $rename.new -notin 'Removed', 'Internal'
                                    note_html = (ConvertTo-Html (Get-Optional $rename 'note')) -replace '^<p>(.*)</p>$', '$1'
                                }
                            })
                        renames_notes = @(Get-Optional $entry 'renames' | Where-Object { $_ -and (Get-Optional $_ 'note') }).Count -gt 0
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
    $prefix = 'v' + ($version.version -replace '\.', '-')
    $version.anchor = $prefix
    foreach ($area in $version.areas) {
        $area.anchor = "$prefix-$($area.id)"
        $area.count = @($area.entries).Count
        foreach ($entry in $area.entries) {
            if (-not $entry.action_label) { throw "Version $($version.version), $($area.id): unknown action '$($entry.action)'." }
        }
    }
}

# Releases --------------------------------------------------------------------------------------
$kinds = [ordered]@{ added = 'Added'; changed = 'Changed'; fixed = 'Fixed'; performance = 'Performance'; removed = 'Removed' }
# Releases with more changes than this list them by package, collapsed.
$collapseAbove = 24

function Get-MajorMinor([string] $Text) {
    if ($Text -match '^(\d+)\.(\d+)(\.|$)') { return "$($Matches[1]).$($Matches[2])" }
    return $null
}
# Pads every number so that 4.0.10 sorts after 4.0.9.
function Get-VersionKey([string] $Version) {
    [regex]::Replace($Version, '\d+', { param($match) $match.Value.PadLeft(10, '0') })
}
function Get-PackageList([object[]] $Packages) {
    if ($Packages -contains '*') { return 'All packages' }
    $Packages -join ', '
}
function Get-BaselineFrom([object] $Version) { Get-MajorMinor ([string]$Version.baseline) }

$upgradeByVersion = @{}
foreach ($version in $versions) { $upgradeByVersion[$version.version] = $version }

# Older release data names a package by an earlier label; show it under the published package ID.
$packageAliases = @{ 'OfficeIMO.Reader' = 'OfficeIMO.Reader.Core' }

function ConvertTo-Change([object] $Change, [string] $MapVersion) {
    $pr = Get-Optional $Change 'pr'
    $packages = @($Change.packages | ForEach-Object { if ($packageAliases.ContainsKey([string]$_)) { $packageAliases[[string]$_] } else { $_ } } | Select-Object -Unique)
    $breaking = @(Get-Optional $Change 'breaking' | Where-Object { $_ })
    $upgrade = $null
    $areaAnchor = $null
    if ($breaking.Count -and $upgradeByVersion.ContainsKey($MapVersion)) {
        $version = $upgradeByVersion[$MapVersion]
        $area = ($breaking[0] -split '/')[0]
        $anchor = if ($breaking.Count -eq 1) { "$($version.anchor)-$area-$(($breaking[0] -split '/')[1])" } else { "$($version.anchor)-$area" }
        $upgrade = "/upgrading/?from=$(Get-BaselineFrom $version)#$anchor"
        $areaAnchor = "$($version.anchor)-$area"
    }
    [ordered]@{
        kind          = $Change.kind
        kind_label    = $kinds[$Change.kind]
        packages      = ($packages -join '|')
        package_list  = Get-PackageList $packages
        html          = (ConvertTo-Html $Change.description) -replace '^<p>(.*)</p>$', '$1'
        pr            = $pr
        pr_url        = if ($pr) { "https://github.com/EvotecIT/OfficeIMO/pull/$pr" } else { $null }
        breaking      = [bool]$breaking.Count
        upgrade_url   = $upgrade
        upgrade_count = $breaking.Count
        area_anchor   = $areaAnchor
    }
}

$releaseFiles = @(Get-ChildItem -LiteralPath $ChangesDirectory -Filter '*.json' -File | Where-Object Name -ne 'changes.schema.json' | ForEach-Object {
        Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json -Depth 10
    })
$project = Join-Path $ChangesDirectory '../../Sources/OfficeIMO.Word/OfficeIMO.Word.csproj'
$upcoming = if (Test-Path -LiteralPath $project) { [regex]::Match((Get-Content -LiteralPath $project -Raw), '<VersionPrefix>\s*([^<\s]+)').Groups[1].Value } else { '' }
$unreleasedDirectory = Join-Path $ChangesDirectory 'unreleased'
$unreleased = @(if (Test-Path -LiteralPath $unreleasedDirectory) {
        Get-ChildItem -LiteralPath $unreleasedDirectory -Filter '*.json' -File | Sort-Object Name | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json -Depth 10 }
    })
$sources = @($releaseFiles | ForEach-Object { [ordered]@{ version = $_.version; date = $_.date; tag = (Get-Optional $_ 'tag'); summary = (Get-Optional $_ 'summary'); changes = @($_.changes); unreleased = $false } })
if ($unreleased.Count) {
    $sources += [ordered]@{ version = $(if ($upcoming -and -not ($releaseFiles | Where-Object version -eq $upcoming)) { $upcoming } else { 'Unreleased' }); date = ''; tag = $null; summary = $null; changes = $unreleased; unreleased = $true }
}
$sources = @($sources | Sort-Object { [int]$_.unreleased }, { $_.date }, { Get-VersionKey $_.version } -Descending)

# Each upgrade-guide version belongs to the oldest release of the same major and minor version.
$releaseOfUpgrade = @{}
foreach ($source in ($sources | Sort-Object { [int]$_.unreleased }, { $_.date }, { Get-VersionKey $_.version })) {
    $mapVersion = Get-MajorMinor $source.version
    if ($mapVersion -and $upgradeByVersion.ContainsKey($mapVersion) -and -not $releaseOfUpgrade.ContainsKey($mapVersion)) { $releaseOfUpgrade[$mapVersion] = $source }
}
# Releases before 3.6 have their upgrade notes in one document.
$earlierNotes = @{
    '2.0.0' = "$repositoryUrl/Docs/Migration/3.5-and-earlier.md#officeimo-1x-to-20"
    '3.0.0' = "$repositoryUrl/Docs/Migration/3.5-and-earlier.md#officeimo-2x-to-30"
}

function New-ChangeGroup([string] $Name, [object[]] $Changes) {
    [ordered]@{
        package = $Name
        count   = $Changes.Count
        counts  = @(foreach ($kind in $kinds.Keys) {
                $count = @($Changes | Where-Object kind -eq $kind).Count
                if ($count) { [ordered]@{ kind = $kind; label = $kinds[$kind]; count = $count } }
            })
        changes = $Changes
    }
}

$releases = foreach ($source in $sources) {
    $mapVersion = Get-MajorMinor $source.version
    $changes = @($source.changes | ForEach-Object { ConvertTo-Change $_ $mapVersion })
    if ($mapVersion -and $upgradeByVersion.ContainsKey($mapVersion)) {
        # Breaking changes first, in the order of the upgrade guide's areas.
        $areaOrder = @($upgradeByVersion[$mapVersion].areas | ForEach-Object { $_.anchor })
        $position = 0
        $changes = @($changes | ForEach-Object { [pscustomobject]@{ Change = $_; Position = $position++ } } |
                Sort-Object { if ($_.Change.breaking) { 0 } else { 1 } }, { if ($_.Change.breaking) { $areaOrder.IndexOf([string]$_.Change.area_anchor) } else { 0 } }, Position |
                ForEach-Object Change)
    }
    $breaking = $null
    if ($mapVersion -and $releaseOfUpgrade.ContainsKey($mapVersion) -and $releaseOfUpgrade[$mapVersion] -eq $source) {
        $upgradeVersion = $upgradeByVersion[$mapVersion]
        $from = Get-BaselineFrom $upgradeVersion
        $breaking = [ordered]@{
            count       = @($upgradeVersion.areas | ForEach-Object { $_.entries }).Count
            from        = $from
            upgrade_url = "/upgrading/?from=$from"
            document    = $upgradeVersion.doc_url
            areas       = @(foreach ($area in $upgradeVersion.areas) { [ordered]@{ title = $area.title; count = $area.count; url = "/upgrading/?from=$from#$($area.anchor)" } })
        }
    } elseif ($earlierNotes.ContainsKey($source.version)) {
        $breaking = [ordered]@{ count = 0; from = ''; upgrade_url = $earlierNotes[$source.version]; document = $earlierNotes[$source.version]; areas = @() }
    }
    $id = $source.version
    # A long release without a written summary leads with its additions, one per package.
    $highlights = @()
    if ($changes.Count -gt $collapseAbove -and -not $source.summary) {
        $seen = @{}
        $highlights = @($changes | Where-Object { $_.kind -eq 'added' -and -not $seen.ContainsKey($_.packages) -and ($seen[$_.packages] = $true) } | Select-Object -First 6)
    }
    $counts = @(foreach ($kind in $kinds.Keys) {
            $count = @($changes | Where-Object kind -eq $kind).Count
            if ($count) { [ordered]@{ kind = $kind; label = $kinds[$kind]; count = $count } }
        })
    $grouped = $changes.Count -gt $collapseAbove
    # Assign, don't use an if-expression: that would unroll a one-change array into an object.
    $flat = @()
    if (-not $grouped) { $flat = $changes }
    # Packages with only a change or two share one "Other packages" group at the end.
    $groups = @()
    if ($grouped) {
        $byPackage = @($changes | Group-Object { if ($_.packages -eq '*') { 'All packages' } else { ($_.packages -split '\|')[0] } })
        $small = @($byPackage | Where-Object Count -lt 3)
        $groups = @(@($byPackage | Where-Object Count -ge 3 |
                    Sort-Object @{ Expression = { $_.Name -eq 'All packages' }; Descending = $true }, @{ Expression = 'Count'; Descending = $true }, Name |
                    ForEach-Object { New-ChangeGroup $_.Name @($_.Group) }) +
            @(if ($small.Count -gt 1) { New-ChangeGroup 'Other packages' @($small | ForEach-Object { $_.Group }) } elseif ($small.Count) { New-ChangeGroup $small[0].Name @($small[0].Group) }))
    }
    [ordered]@{
        version      = $source.version
        id           = $id
        date         = $source.date
        date_label   = if ($source.date) { ([datetime]::ParseExact($source.date, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)).ToString('d MMMM yyyy', [cultureinfo]::InvariantCulture) } else { '' }
        unreleased   = $source.unreleased
        url          = if ($source.tag) { "https://github.com/EvotecIT/OfficeIMO/releases/tag/$($source.tag)" } else { $null }
        summary_html = ConvertTo-Html $source.summary
        highlights   = $highlights
        total        = $changes.Count
        counts       = $counts
        breaking     = $breaking
        grouped      = $grouped
        groups       = $groups
        changes      = $flat
    }
}
$releases = @($releases)

foreach ($version in $versions) {
    $release = if ($releaseOfUpgrade.ContainsKey($version.version)) { $releaseOfUpgrade[$version.version] } else { $null }
    $version.release_label = if (-not $release) { '' } elseif ($release.unreleased) { "$($release.version) (unreleased)" } else { $release.version }
    $version.release_url = if ($release) { "/changelog/#$($release.version)" } else { '' }
}

$allEntries = @($versions | ForEach-Object { $_.areas } | ForEach-Object { $_.entries })
$allChanges = @($releases | ForEach-Object { if ($_.grouped) { $_.groups | ForEach-Object { $_.changes } } else { $_.changes } })
$packageNames = @(@($allEntries | ForEach-Object { $_.packages -split ' ' }) + @($allChanges | ForEach-Object { $_.packages -split '\|' }) |
        Where-Object { $_ -and $_ -ne '*' } | Sort-Object -Unique)
$usedActions = @($allEntries | ForEach-Object action | Sort-Object -Unique)
$result = [ordered]@{
    releases = $releases
    upgrade  = [ordered]@{
        versions = @($versions)
        earlier  = [ordered]@{ title = '3.5 and earlier'; url = "$repositoryUrl/Docs/Migration/3.5-and-earlier.md" }
        actions  = @(foreach ($key in $actionLabels.Keys) { if ($key -in $usedActions) { [ordered]@{ id = $key; label = $actionLabels[$key] } } })
        entries  = $allEntries.Count
        # The tab counts the notes for the default view, from the previous release to the newest.
        entries_label = @($versions[-1].areas | ForEach-Object { $_.entries }).Count.ToString('N0', [cultureinfo]::InvariantCulture)
    }
    packages = $packageNames
    kinds    = @(foreach ($key in $kinds.Keys) { [ordered]@{ id = $key; label = $kinds[$key] } })
    changes  = $allChanges.Count
    changes_label = $allChanges.Count.ToString('N0', [cultureinfo]::InvariantCulture)
}
$directory = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
[System.IO.File]::WriteAllText($OutputPath, ($result | ConvertTo-Json -Depth 14 -Compress), [System.Text.UTF8Encoding]::new($false))
[pscustomobject]@{ Path = $OutputPath; Releases = $releases.Count; Changes = $allChanges.Count; UpgradeNotes = $allEntries.Count }
