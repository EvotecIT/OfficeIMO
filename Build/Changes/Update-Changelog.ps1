#Requires -Version 7.0
<#
.SYNOPSIS
Validates the changelog, folds unreleased changes into a release and writes its release notes.

.DESCRIPTION
Every user-visible change adds one file under Build/Changes/unreleased, and each release has a
Build/Changes/<version>.json file; README.md and changes.schema.json describe both. A breaking
change lists the upgrade notes it needs in Build/ApiMap/<major.minor> under "breaking".

Without -Release the script only validates every file and fails on the problems it finds. It also
checks the upgrade notes both ways: every "breaking" reference names an entry of that version's API
map, and every entry of a version's API map is referenced by a change of that version. Unreleased
changes belong to the version in OfficeIMO.Word.csproj.
With -Release it moves the unreleased changes into <version>.json (creating it, or adding to an
existing one so a repeated run is safe) and deletes the unreleased files. With -NotesPath it writes
the release notes for -Version as Markdown, ready for the GitHub release.

.EXAMPLE
./Build/Changes/Update-Changelog.ps1

.EXAMPLE
./Build/Changes/Update-Changelog.ps1 -Release -Version 4.0.0 -NotesPath ./Artefacts/release-notes.md
#>
[CmdletBinding(DefaultParameterSetName = 'Validate')]
param(
    [Parameter(ParameterSetName = 'Release', Mandatory)]
    [switch] $Release,

    [Parameter(ParameterSetName = 'Release', Mandatory)]
    [Parameter(ParameterSetName = 'Notes', Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string] $Version,

    # Release date; today (UTC) by default.
    [Parameter(ParameterSetName = 'Release')]
    [datetime] $Date = [datetime]::UtcNow,

    # GitHub release tag for a new release file; OfficeIMO-v<version> by default.
    [Parameter(ParameterSetName = 'Release')]
    [string] $Tag,

    [Parameter(ParameterSetName = 'Release')]
    [Parameter(ParameterSetName = 'Notes', Mandatory)]
    [string] $NotesPath,

    [string] $ChangesDirectory = $PSScriptRoot,

    # The API map with the upgrade notes; checks against it are skipped when it does not exist.
    [string] $ApiMapDirectory = (Join-Path $ChangesDirectory '../ApiMap'),

    # The version unreleased changes will ship in: by default the OfficeIMO.Word version, or the newest API map
    # version when a map for a later release exists. A release checks them against its own version.
    [string] $UpcomingVersion
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$Kinds = [ordered]@{ added = 'Added'; changed = 'Changed'; fixed = 'Fixed'; performance = 'Performance'; removed = 'Removed' }
$unreleasedDirectory = Join-Path $ChangesDirectory 'unreleased'
$problems = [System.Collections.Generic.List[string]]::new()

function Get-Optional([object] $Object, [string] $Name) {
    $property = $Object.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}
# Returns the file's JSON object, or records a problem and returns nothing for invalid JSON,
# null, arrays and other values.
function Read-Json([System.IO.FileInfo] $File, [string] $Where) {
    try { $value = Get-Content -LiteralPath $File.FullName -Raw | ConvertFrom-Json -Depth 10 -NoEnumerate }
    catch { $problems.Add("${Where}: not valid JSON ($($_.Exception.Message))."); return $null }
    if ($value -isnot [System.Management.Automation.PSCustomObject]) { $problems.Add("${Where}: must hold one JSON object."); return $null }
    return $value
}
function Get-MajorMinor([string] $Text) {
    if ($Text -match '^(\d+)\.(\d+)(\.|$)') { return "$($Matches[1]).$($Matches[2])" }
    return $null
}
# Release notes link to the website's upgrade view, which starts after the given version.
function Get-UpgradeUrl([string] $From, [string] $Anchor) {
    "https://officeimo.com/upgrading/?from=$From$(if ($Anchor) { "#$Anchor" })"
}
function Test-Change([object] $Change, [string] $Where) {
    $allowed = '$schema', 'kind', 'packages', 'description', 'pr', 'breaking'
    foreach ($name in @($Change.PSObject.Properties.Name | Where-Object { $_ -notin $allowed })) { $problems.Add("${Where}: unknown field '$name'.") }
    $kind = Get-Optional $Change 'kind'
    if (-not $Kinds.Contains([string]$kind)) { $problems.Add("${Where}: kind must be one of $($Kinds.Keys -join ', ').") }
    $packages = @(Get-Optional $Change 'packages' | Where-Object { $_ })
    if ($packages.Count -eq 0 -or @($packages | Where-Object { $_ -isnot [string] }).Count) { $problems.Add("${Where}: list at least one package.") }
    if (@($packages | Group-Object | Where-Object Count -gt 1).Count) { $problems.Add("${Where}: a package is listed twice.") }
    $description = Get-Optional $Change 'description'
    if ($description -isnot [string] -or [string]::IsNullOrWhiteSpace($description)) { $problems.Add("${Where}: description must be a non-empty string.") }
    elseif ($description -match '\n\s*\n') { $problems.Add("${Where}: description must be one paragraph.") }
    $pr = Get-Optional $Change 'pr'
    if ($null -ne $pr -and ($pr -isnot [long] -and $pr -isnot [int] -or $pr -lt 1)) { $problems.Add("${Where}: pr must be a pull request number.") }
    $breaking = $null
    if ($Change.PSObject.Properties['breaking']) { $breaking = $Change.breaking }
    if ($null -ne $breaking) {
        if ($breaking -isnot [array] -or $breaking.Count -eq 0 -or @($breaking | Where-Object { $_ -isnot [string] -or $_ -notmatch '^[a-z0-9-]+/[a-z0-9-]+$' }).Count) {
            $problems.Add("${Where}: breaking must list upgrade notes as 'area/entry-id'.")
        } elseif (@($breaking | Group-Object | Where-Object Count -gt 1).Count) {
            $problems.Add("${Where}: an upgrade note is listed twice.")
        }
    }
}
# Records which upgrade notes a change references, under the API map version it ships in.
$references = @{}
function Add-References([object] $Change, [string] $MapVersion, [string] $Where) {
    if (-not $Change.PSObject.Properties['breaking'] -or $Change.breaking -isnot [array]) { return }
    foreach ($reference in $Change.breaking) {
        if (-not $MapVersion) { $problems.Add("${Where}: breaking needs a release version with a major and minor number."); return }
        $references["$MapVersion|$reference"] = $Where
    }
}

# A release files the unreleased changes under its version, so their upgrade notes must be in that version's API map.
if ($Release) { $UpcomingVersion = $Version }
if (-not $UpcomingVersion) {
    $project = Join-Path $ChangesDirectory '../../Sources/OfficeIMO.Word/OfficeIMO.Word.csproj'
    if (Test-Path -LiteralPath $project) {
        $UpcomingVersion = [regex]::Match((Get-Content -LiteralPath $project -Raw), '<VersionPrefix>\s*([^<\s]+)').Groups[1].Value
    }
    # The project version is only raised at the release, after the upgrade notes for it are written.
    if (Test-Path -LiteralPath $ApiMapDirectory) {
        $newestMap = Get-ChildItem -LiteralPath $ApiMapDirectory -Directory | Where-Object { $_.Name -match '^\d+\.\d+$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'release.json')) } |
            Sort-Object { [version]$_.Name } | Select-Object -Last 1
        $current = Get-MajorMinor $UpcomingVersion
        if ($newestMap -and (-not $current -or [version]$newestMap.Name -gt [version]$current)) { $UpcomingVersion = $newestMap.Name }
    }
}

# Package IDs a new change or upgrade note may name: every project's PackageId (its file name when it sets none),
# plus the labels for the module, the app and the site. Released files keep the names they were published with.
$sourcesDirectory = Join-Path $ChangesDirectory '../../Sources'
$knownPackages = $null
if (Test-Path -LiteralPath $sourcesDirectory) {
    $knownPackages = [System.Collections.Generic.HashSet[string]]::new([string[]]@('*', 'PSWriteOffice', 'OfficeIMO Studio', 'Website'), [StringComparer]::Ordinal)
    foreach ($project in Get-ChildItem -LiteralPath $sourcesDirectory -Filter '*.csproj' -File -Recurse) {
        $id = [regex]::Match((Get-Content -LiteralPath $project.FullName -Raw), '<PackageId>\s*([^<\s]+)').Groups[1].Value
        [void]$knownPackages.Add($(if ($id) { $id } else { $project.BaseName }))
    }
}
function Test-PackageNames([object[]] $Packages, [string] $Where) {
    if (-not $knownPackages) { return }
    foreach ($package in @($Packages | Where-Object { $_ -is [string] -and -not $knownPackages.Contains($_) })) {
        $problems.Add("${Where}: '$package' is not a package ID; use the PackageId as it is published.")
    }
}

# Unreleased changes: one object per file.
$unreleased = @(if (Test-Path -LiteralPath $unreleasedDirectory) { Get-ChildItem -LiteralPath $unreleasedDirectory -File | Where-Object Name -ne '.gitkeep' | Sort-Object Name })
foreach ($file in $unreleased) {
    if ($file.Extension -ne '.json') { $problems.Add("unreleased/$($file.Name): only .json files belong here."); continue }
    if ($file.BaseName -notmatch '^[a-z0-9]+(-[a-z0-9]+)*$') { $problems.Add("unreleased/$($file.Name): name it with lowercase words joined by hyphens.") }
    $change = Read-Json $file "unreleased/$($file.Name)"
    if ($change) { Test-Change $change "unreleased/$($file.Name)"; Test-PackageNames @(Get-Optional $change 'packages') "unreleased/$($file.Name)"; Add-References $change (Get-MajorMinor $UpcomingVersion) "unreleased/$($file.Name)" }
}

# Releases: one file per version.
$releases = @{}
foreach ($file in Get-ChildItem -LiteralPath $ChangesDirectory -Filter '*.json' -File | Where-Object Name -ne 'changes.schema.json') {
    $data = Read-Json $file $file.Name
    if (-not $data) { continue }
    $where = $file.Name
    foreach ($name in @($data.PSObject.Properties.Name | Where-Object { $_ -notin '$schema', 'version', 'date', 'tag', 'summary', 'changes' })) { $problems.Add("${where}: unknown field '$name'.") }
    $fileVersion = [string](Get-Optional $data 'version')
    if ($fileVersion -ne $file.BaseName) { $problems.Add("${where}: version must match the file name.") }
    $parsedDate = [datetime]::MinValue
    if (-not [datetime]::TryParseExact([string](Get-Optional $data 'date'), 'yyyy-MM-dd', [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref] $parsedDate)) {
        $problems.Add("${where}: date must be a real date as yyyy-MM-dd.")
    }
    $summary = Get-Optional $data 'summary'
    if ($null -ne $summary -and ($summary -isnot [string] -or [string]::IsNullOrWhiteSpace($summary))) { $problems.Add("${where}: summary must be a non-empty string.") }
    $index = 0
    # Read the property directly: a function or if-expression would unroll the array.
    $changes = $null
    if ($data.PSObject.Properties['changes']) { $changes = $data.changes }
    if ($changes -isnot [array]) { $problems.Add("${where}: changes must be an array.") }
    else {
        foreach ($change in $changes) {
            if ($change -isnot [System.Management.Automation.PSCustomObject]) { $problems.Add("$where change ${index}: must be a change object.") }
            else { Test-Change $change "$where change $index"; Add-References $change (Get-MajorMinor $fileVersion) "$where change $index" }
            $index++
        }
    }
    $releases[$file.BaseName] = $data
}
# Upgrade notes: every version folder of the API map (release.json plus one file per area).
$notes = @{}
$mapVersions = @{}
if (Test-Path -LiteralPath $ApiMapDirectory) {
    foreach ($folder in Get-ChildItem -LiteralPath $ApiMapDirectory -Directory | Where-Object { $_.Name -match '^\d+\.\d+$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'release.json')) }) {
        $map = Get-Content -LiteralPath (Join-Path $folder.FullName 'release.json') -Raw | ConvertFrom-Json -Depth 8
        $mapVersions[$folder.Name] = $map
        foreach ($area in @($map.files)) {
            $areaData = Get-Content -LiteralPath (Join-Path $folder.FullName "$area.json") -Raw | ConvertFrom-Json -Depth 12
            Test-PackageNames @(Get-Optional $areaData 'packages') "Build/ApiMap/$($folder.Name)/$area.json"
            foreach ($entry in @($areaData.entries)) { $notes["$($folder.Name)|$area/$($entry.id)"] = $entry.title }
        }
    }
    foreach ($key in $references.Keys) {
        if (-not $notes.ContainsKey($key)) {
            $mapVersion, $reference = $key -split '\|', 2
            $problems.Add("$($references[$key]): breaking lists '$reference', which is not an entry of Build/ApiMap/$mapVersion.")
        }
    }
    foreach ($key in $notes.Keys) {
        if (-not $references.ContainsKey($key)) {
            $mapVersion, $reference = $key -split '\|', 2
            $problems.Add("Build/ApiMap/$mapVersion entry '$reference' has no change that lists it under breaking.")
        }
    }
}
if ($problems.Count) { throw "The changelog has problems:`n" + (($problems | Sort-Object -Unique) -join "`n") }

if ($PSCmdlet.ParameterSetName -eq 'Validate') {
    [pscustomobject]@{ Releases = $releases.Count; Changes = @($releases.Values | ForEach-Object { @($_.changes) }).Count; Unreleased = $unreleased.Count }
    return
}

$releasePath = Join-Path $ChangesDirectory "$Version.json"
if ($Release) {
    $existing = $releases[$Version]
    $changes = [System.Collections.Generic.List[object]]::new()
    # A fold that stopped before deleting every unreleased file is resumed by running it again:
    # skip changes the release file already holds, so they aren't added twice.
    $key = { param($change) ConvertTo-Json -Compress -Depth 10 -InputObject ([ordered]@{ kind = $change.kind; packages = @($change.packages); description = $change.description; pr = Get-Optional $change 'pr'; breaking = @(Get-Optional $change 'breaking') }) }
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    if ($existing) { foreach ($change in @($existing.changes)) { $changes.Add($change); [void]$seen.Add((& $key $change)) } }
    foreach ($file in $unreleased) {
        $change = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json -Depth 10
        $folded = [ordered]@{ kind = $change.kind; packages = @($change.packages); description = $change.description }
        if ($change.PSObject.Properties['pr']) { $folded.pr = $change.pr }
        if ($change.PSObject.Properties['breaking']) { $folded.breaking = @($change.breaking) }
        if ($seen.Add((& $key $change))) { $changes.Add($folded) }
    }
    $document = [ordered]@{ '$schema' = './changes.schema.json'; version = $Version; date = if ($existing) { $existing.date } else { $Date.ToString('yyyy-MM-dd') } }
    $document.tag = if ($existing -and (Get-Optional $existing 'tag')) { $existing.tag } elseif ($Tag) { $Tag } else { "OfficeIMO-v$Version" }
    if ($existing -and (Get-Optional $existing 'summary')) { $document.summary = $existing.summary }
    $document.changes = $changes.ToArray()
    [System.IO.File]::WriteAllText($releasePath, ($document | ConvertTo-Json -Depth 10) + "`n", [System.Text.UTF8Encoding]::new($false))
    foreach ($file in $unreleased) { Remove-Item -LiteralPath $file.FullName }
    $releases[$Version] = Get-Content -LiteralPath $releasePath -Raw | ConvertFrom-Json -Depth 10
}

if ($NotesPath) {
    $data = $releases[$Version]
    if (-not $data) { throw "No changelog for $Version. Run with -Release first." }
    $lines = [System.Collections.Generic.List[string]]::new()
    $summary = Get-Optional $data 'summary'
    if ($summary) { $lines.Add($summary.Trim()); $lines.Add('') }
    $isBreaking = { param($change) $change.PSObject.Properties['breaking'] -and @($change.breaking).Count }
    $breakingChanges = @($data.changes | Where-Object { & $isBreaking $_ })
    if ($breakingChanges.Count) {
        $mapVersion = Get-MajorMinor $Version
        $from = Get-MajorMinor ([string](Get-Optional $mapVersions[$mapVersion] 'baseline'))
        $anchorPrefix = 'v' + ($mapVersion -replace '\.', '-')
        # In the order of the upgrade guide's areas.
        $areaOrder = @(Get-Optional $mapVersions[$mapVersion] 'files')
        $breakingChanges = @($breakingChanges | Sort-Object { $areaOrder.IndexOf((@($_.breaking)[0] -split '/')[0]) })
        $lines.Add('## Breaking changes')
        $lines.Add('')
        $lines.Add("Code written for $from needs changes. The [upgrade guide]($(Get-UpgradeUrl $from)) lists each one with the API to use instead.")
        $lines.Add('')
        foreach ($change in $breakingChanges) {
            $pr = Get-Optional $change 'pr'
            $area = (@($change.breaking)[0] -split '/')[0]
            $lines.Add("- $($change.description.Trim())$(if ($pr) { " (#$pr)" }) [Upgrade notes]($(Get-UpgradeUrl $from "$anchorPrefix-$area"))")
        }
        $lines.Add('')
    }
    foreach ($kind in $Kinds.Keys) {
        $ofKind = @($data.changes | Where-Object { $_.kind -eq $kind -and -not (& $isBreaking $_) })
        if (-not $ofKind.Count) { continue }
        $lines.Add("## $($Kinds[$kind])")
        $lines.Add('')
        foreach ($change in $ofKind) {
            $pr = Get-Optional $change 'pr'
            $lines.Add("- $($change.description.Trim())$(if ($pr) { " (#$pr)" })")
        }
        $lines.Add('')
    }
    if ($lines.Count -eq 0) { $lines.Add("No changes were recorded for $Version.") }
    $directory = Split-Path -Parent $NotesPath
    if ($directory -and -not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
    [System.IO.File]::WriteAllText($NotesPath, (($lines -join "`n").TrimEnd() + "`n"), [System.Text.UTF8Encoding]::new($false))
}
[pscustomobject]@{ Version = $Version; Path = $releasePath; Changes = @($releases[$Version].changes).Count; Notes = $NotesPath }
