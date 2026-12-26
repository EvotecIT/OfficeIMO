#Requires -Version 7.0
<#
.SYNOPSIS
Builds the data for the roadmap page (/roadmap/) from Docs/ROADMAP.md and Docs/Roadmap.

.DESCRIPTION
Docs/ROADMAP.md is the index: its "## Areas" section groups the area files and gives their order. Each file in
Docs/Roadmap holds one area: a title, an introduction, "##" groups and one line per open item, written as
"- **Name**: text". Writes data/roadmap.json, which is generated at build time and is not committed.
Fails when an area file is missing from the index, does not follow the format, or links to a file, area or
group that does not exist, or uses one link text for two pages.

.PARAMETER ListAnchors
Returns the anchors of the roadmap page instead of writing the data: one for each area, and one for each group.
#>
[CmdletBinding()]
param(
    [string] $RepositoryRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
    [string] $OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'data/roadmap.json'),
    [switch] $ListAnchors
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$repository = (Resolve-Path -LiteralPath $RepositoryRoot).Path
$repositoryUrl = 'https://github.com/EvotecIT/OfficeIMO/blob/master'
$areaDirectory = Join-Path $repository 'Docs/Roadmap'
$problems = [System.Collections.Generic.List[string]]::new()

# GitHub heading anchors: lower case, punctuation other than hyphens removed, spaces as hyphens.
function Get-Slug([string] $Heading) { (($Heading.ToLowerInvariant() -replace '[^\p{L}\p{Nd}\s_-]', '') -replace '\s', '-') }

# Index: "### Group" headings and "- [Area](Roadmap/area.md)" lines below "## Areas".
$sections = [System.Collections.Generic.List[object]]::new()
$inAreas = $false
foreach ($line in Get-Content -LiteralPath (Join-Path $repository 'Docs/ROADMAP.md')) {
    if ($line -match '^##\s+(.+?)\s*$') { $inAreas = $Matches[1] -eq 'Areas'; continue }
    if (-not $inAreas) { continue }
    if ($line -match '^###\s+(.+?)\s*$') { $sections.Add([pscustomobject]@{ Title = $Matches[1]; Files = [System.Collections.Generic.List[string]]::new() }); continue }
    if ($line -match '^- \[[^\]]+\]\(Roadmap/([^)/]+\.md)\)') { $sections[-1].Files.Add($Matches[1]) }
}

$areas = [ordered]@{}
foreach ($file in $sections.Files) {
    $path = Join-Path $areaDirectory $file
    if (-not (Test-Path -LiteralPath $path)) { $problems.Add("The index lists '$file', which doesn't exist."); continue }
    if ($areas.Contains($file)) { $problems.Add("The index lists '$file' twice."); continue }
    $id = [System.IO.Path]::GetFileNameWithoutExtension($file)
    $area = [pscustomobject]@{ Id = $id; File = $file; Title = ''; Intro = ''; Groups = [System.Collections.Generic.List[object]]::new() }
    $number = 0
    foreach ($line in Get-Content -LiteralPath $path) {
        $number++
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -match '^# (.+)$' -and -not $area.Title) { $area.Title = $Matches[1].Trim() }
        elseif ($line -match '^## (.+)$') {
            $area.Groups.Add([pscustomobject]@{ Title = $Matches[1].Trim(); Slug = Get-Slug $Matches[1].Trim(); Items = [System.Collections.Generic.List[object]]::new() })
        } elseif ($line -match '^- \*\*(.+?)\*\*: (.+)$' -and $area.Groups.Count) {
            $area.Groups[-1].Items.Add([pscustomobject]@{ Name = $Matches[1]; Text = $Matches[2] })
        } elseif ($line -match '^[^#\-\s]' -and $area.Title -and -not $area.Intro -and -not $area.Groups.Count) { $area.Intro = $line }
        else { $problems.Add("${file}:$number doesn't follow the format: a title, one introduction line, '## Group' headings and '- **Name**: text' items.") }
    }
    if (-not $area.Title -or -not $area.Intro) { $problems.Add("$file needs a title and an introduction.") }
    foreach ($group in $area.Groups) {
        if (-not $group.Items.Count) { $problems.Add("${file}: the group '$($group.Title)' has no items; remove it.") }
    }
    foreach ($repeated in $area.Groups | Group-Object Slug | Where-Object Count -gt 1) { $problems.Add("${file}: two groups have the anchor '$($repeated.Name)'.") }
    $areas[$file] = $area
}
foreach ($file in Get-ChildItem -LiteralPath $areaDirectory -Filter '*.md' -File) {
    if (-not $areas.Contains($file.Name)) { $problems.Add("The index in Docs/ROADMAP.md doesn't list '$($file.Name)'.") }
}

$anchors = @(foreach ($area in $areas.Values) { $area.Id; foreach ($group in $area.Groups) { "$($area.Id)-$($group.Slug)" } })
foreach ($repeated in $anchors | Group-Object | Where-Object Count -gt 1) { $problems.Add("The page would have the anchor '$($repeated.Name)' twice.") }

# Links between areas stay on the page; other repository links open on GitHub.
function ConvertTo-Html([string] $Markdown, [object] $Area) {
    $Markdown = [regex]::Replace($Markdown, '\]\((?!https?:|mailto:)([^)#\s]*)(#[^)\s]+)?\)', {
            param($m)
            $target = $m.Groups[1].Value
            $fragment = $m.Groups[2].Value
            if (-not $target -or $target -match '^[^/]+\.md$') {
                $id = if ($target) { [System.IO.Path]::GetFileNameWithoutExtension($target) } else { $Area.Id }
                $anchor = $id + $(if ($fragment) { '-' + $fragment.Substring(1) } else { '' })
                if ($anchor -notin $anchors) { $problems.Add("$($Area.File) links to '$target$fragment', which doesn't exist.") }
                return "](#$anchor)"
            }
            $full = [System.IO.Path]::GetFullPath((Join-Path $areaDirectory $target))
            $relative = [System.IO.Path]::GetRelativePath($repository, $full).Replace('\', '/')
            if ($relative.StartsWith('..') -or -not (Test-Path -LiteralPath $full)) { $problems.Add("$($Area.File) links to '$target', which doesn't exist.") }
            "]($repositoryUrl/$relative$fragment)"
        })
    ((ConvertFrom-Markdown -InputObject $Markdown).Html.Trim()) -replace '^<p>(.*)</p>$', '$1'
}

# The page shows every area next to the site menu, and the site audit rejects a link text that leads to two pages.
$linkTargets = @{}
function Add-MenuLinks([object] $Node) {
    foreach ($entry in @($Node)) {
        if ($entry -isnot [pscustomobject]) { continue }
        $names = @($entry.PSObject.Properties.Name)
        if ('Title' -in $names -and 'Url' -in $names -and $entry.Url) { $linkTargets[[string] $entry.Title] = [pscustomobject]@{ Target = [string] $entry.Url; Source = 'the site menu' } }
        foreach ($property in $entry.PSObject.Properties) { Add-MenuLinks $property.Value }
    }
}
Add-MenuLinks (Get-Content -LiteralPath (Join-Path $repository 'Website/site.json') -Raw | ConvertFrom-Json).Navigation
foreach ($file in $areas.Keys) {
    foreach ($link in [regex]::Matches((Get-Content -LiteralPath (Join-Path $areaDirectory $file) -Raw), '\[([^\]]+)\]\(([^)#\s]+)')) {
        $text = $link.Groups[1].Value -replace '[`*]', ''
        $target = $link.Groups[2].Value
        # Links between areas stay on the page, so the audit skips them.
        if ($target -match '^[^/:]+\.md$') { continue }
        $known = $linkTargets[$text]
        if (-not $known) { $linkTargets[$text] = [pscustomobject]@{ Target = $target; Source = $file } }
        elseif ($known.Target -ne $target) {
            $problems.Add("The link text '$text' leads to '$target' in $file and to '$($known.Target)' in $($known.Source). Name the page in the text, for example 'PDF support matrix' instead of 'support matrix'.")
        }
    }
}

$result = [ordered]@{
    items    = 0
    sections = @(foreach ($section in $sections) {
            [ordered]@{
                title = $section.Title
                areas = @(foreach ($file in $section.Files) {
                        $area = $areas[$file]
                        if (-not $area) { continue }
                        [ordered]@{
                            id         = $area.Id
                            title      = $area.Title
                            intro_html = ConvertTo-Html $area.Intro $area
                            source_url = "$repositoryUrl/Docs/Roadmap/$($area.File)"
                            count      = ($area.Groups | ForEach-Object { $_.Items.Count } | Measure-Object -Sum).Sum
                            groups     = @(foreach ($group in $area.Groups) {
                                    [ordered]@{
                                        id    = "$($area.Id)-$($group.Slug)"
                                        title = $group.Title
                                        items = @(foreach ($item in $group.Items) {
                                                [ordered]@{ name_html = ConvertTo-Html $item.Name $area; text_html = ConvertTo-Html $item.Text $area }
                                            })
                                    }
                                })
                        }
                    })
            }
        })
}
if ($problems.Count) {
    $problems | ForEach-Object { Write-Host "Roadmap: $_" }
    throw "The roadmap has $($problems.Count) problem(s)."
}
if ($ListAnchors) { return $anchors }

$result.items = ($result.sections | ForEach-Object { $_.areas } | ForEach-Object { $_.count } | Measure-Object -Sum).Sum
[System.IO.File]::WriteAllText($OutputPath, ($result | ConvertTo-Json -Depth 10 -Compress), [System.Text.UTF8Encoding]::new($false))
[pscustomobject]@{ Path = $OutputPath; Areas = $areas.Count; Items = $result.items }
