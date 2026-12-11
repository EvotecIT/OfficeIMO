#Requires -Version 7.0
<#
.SYNOPSIS
Validates the changelog, folds unreleased changes into a release and writes its release notes.

.DESCRIPTION
Every user-visible change adds one file under Build/Changes/unreleased, and each release has a
Build/Changes/<version>.json file; README.md and changes.schema.json describe both.

Without -Release the script only validates every file and fails on the first problems it finds.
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

    [string] $ChangesDirectory = $PSScriptRoot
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
function Test-Change([object] $Change, [string] $Where, [bool] $RequirePullRequest) {
    $allowed = '$schema', 'kind', 'packages', 'description', 'pr'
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
    if ($RequirePullRequest -and $null -eq $pr) { $problems.Add("${Where}: pr is required.") }
}

# Unreleased changes: one object per file.
$unreleased = @(if (Test-Path -LiteralPath $unreleasedDirectory) { Get-ChildItem -LiteralPath $unreleasedDirectory -File | Where-Object Name -ne '.gitkeep' | Sort-Object Name })
foreach ($file in $unreleased) {
    if ($file.Extension -ne '.json') { $problems.Add("unreleased/$($file.Name): only .json files belong here."); continue }
    if ($file.BaseName -notmatch '^[a-z0-9]+(-[a-z0-9]+)*$') { $problems.Add("unreleased/$($file.Name): name it with lowercase words joined by hyphens.") }
    $change = Read-Json $file "unreleased/$($file.Name)"
    if ($change) { Test-Change $change "unreleased/$($file.Name)" $true }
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
    if ([string](Get-Optional $data 'date') -notmatch '^\d{4}-\d{2}-\d{2}$') { $problems.Add("${where}: date must be yyyy-MM-dd.") }
    $index = 0
    # Read the property directly: a function or if-expression would unroll the array.
    $changes = $null
    if ($data.PSObject.Properties['changes']) { $changes = $data.changes }
    if ($changes -isnot [array]) { $problems.Add("${where}: changes must be an array.") }
    else {
        foreach ($change in $changes) {
            if ($change -isnot [System.Management.Automation.PSCustomObject]) { $problems.Add("$where change ${index}: must be a change object.") }
            else { Test-Change $change "$where change $index" $false }
            $index++
        }
    }
    $releases[$file.BaseName] = $data
}
if ($problems.Count) { throw "The changelog has problems:`n" + ($problems -join "`n") }

if ($PSCmdlet.ParameterSetName -eq 'Validate') {
    [pscustomobject]@{ Releases = $releases.Count; Changes = @($releases.Values | ForEach-Object { @($_.changes) }).Count; Unreleased = $unreleased.Count }
    return
}

$releasePath = Join-Path $ChangesDirectory "$Version.json"
if ($Release) {
    $existing = $releases[$Version]
    $changes = [System.Collections.Generic.List[object]]::new()
    if ($existing) { foreach ($change in @($existing.changes)) { $changes.Add($change) } }
    foreach ($file in $unreleased) {
        $change = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json -Depth 10
        $changes.Add([ordered]@{ kind = $change.kind; packages = @($change.packages); description = $change.description; pr = $change.pr })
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
    foreach ($kind in $Kinds.Keys) {
        $ofKind = @($data.changes | Where-Object kind -eq $kind)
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
