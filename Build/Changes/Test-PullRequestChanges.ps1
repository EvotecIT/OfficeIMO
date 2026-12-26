#Requires -Version 7.0
<#
.SYNOPSIS
Checks that a pull request which changes the public API adds a change file, and that a breaking
change lists its upgrade notes.

.DESCRIPTION
The public API of each package is tracked in Sources/<project>/PublicAPI.Shipped.txt and
PublicAPI.Unshipped.txt. Comparing them between -Base and -Head tells what the pull request did:

- Any change to those files needs a change file added or edited under Build/Changes/unreleased.
  -SkipChangeFile (the no-changelog label) lifts this for internal changes.
- Removing a shipped API (a line removed from PublicAPI.Shipped.txt, or a *REMOVED* line added to
  PublicAPI.Unshipped.txt) is breaking: one of the pull request's change files must list the upgrade
  notes under "breaking". -SkipChangeFile does not lift this.
- An API that leaves one package and appears unchanged in another in the same pull request has moved, which
  is not breaking: the same code compiles against the new package. It still needs a change file. The other
  package must list it for the same target framework (PublicAPI/<framework>) or for all of its frameworks.

Moving lines from Unshipped to Shipped at a release, or reordering lines, is not a change. That the
"breaking" references name real upgrade notes is checked by Update-Changelog.ps1.

.EXAMPLE
./Build/Changes/Test-PullRequestChanges.ps1 -Base origin/master -Head HEAD
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $Base,

    [string] $Head = 'HEAD',

    # Set by the no-changelog label: the API change is internal and needs no change file.
    [switch] $SkipChangeFile,

    [string] $RepositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

function Invoke-Git([string[]] $Arguments) {
    $output = & git -C $RepositoryRoot @Arguments
    if ($LASTEXITCODE -ne 0) { throw "git $($Arguments -join ' ') failed with exit code $LASTEXITCODE." }
    $output
}
function Get-Lines([string] $Revision, [string] $Path) {
    & git -C $RepositoryRoot cat-file -e "${Revision}:$Path" 2>$null
    if ($LASTEXITCODE -ne 0) {
        # A project that was added or removed has no file on one side. Without the reset a CI step ends with this exit code.
        $global:LASTEXITCODE = 0
        return , [string[]]@()
    }
    , [string[]]@(Invoke-Git @('show', "${Revision}:$Path") | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') })
}

function Get-Api([string[]] $Shipped, [string[]] $Unshipped) {
    $api = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($entry in @($Shipped) + @($Unshipped)) { if ($entry -and -not $entry.StartsWith('*REMOVED*')) { [void]$api.Add($entry) } }
    foreach ($entry in @($Unshipped)) { if ($entry -and $entry.StartsWith('*REMOVED*')) { [void]$api.Remove($entry.Substring(9)) } }
    , $api
}

$changed = @(Invoke-Git @('diff', '--name-status', '--no-renames', "$Base", "$Head"))
$apiFiles = [System.Collections.Generic.List[string]]::new()
$changeFiles = [System.Collections.Generic.List[string]]::new()
foreach ($line in $changed) {
    $status, $path = $line -split "`t", 2
    if ($path -match '^Sources/.+/PublicAPI\.(Shipped|Unshipped)\.txt$') { $apiFiles.Add($path) }
    elseif ($path -match '^Build/Changes/unreleased/[^/]+\.json$' -and $status -ne 'D') { $changeFiles.Add($path) }
}
if ($apiFiles.Count -eq 0) {
    Write-Host 'The public API files did not change.'
    return
}

# A removal is breaking when the API leaves Shipped without a matching *REMOVED* line leaving
# Unshipped (that pair is a release moving the removal into Shipped), or when Unshipped gains
# a *REMOVED* line that was not there before.
$breaking = [System.Collections.Generic.List[object]]::new()
$added = [System.Collections.Generic.Dictionary[string, string[]]]::new([System.StringComparer]::Ordinal)
$apiChanged = [System.Collections.Generic.List[string]]::new()
foreach ($project in @($apiFiles | ForEach-Object { $_.Substring(0, $_.LastIndexOf('/')) } | Sort-Object -Unique)) {
    $shipped = "$project/PublicAPI.Shipped.txt"
    $unshipped = "$project/PublicAPI.Unshipped.txt"
    $shippedBefore = Get-Lines $Base $shipped
    $shippedAfter = [System.Collections.Generic.HashSet[string]]::new([string[]](Get-Lines $Head $shipped), [System.StringComparer]::Ordinal)
    $unshippedBefore = [System.Collections.Generic.HashSet[string]]::new([string[]](Get-Lines $Base $unshipped), [System.StringComparer]::Ordinal)
    $unshippedAfter = Get-Lines $Head $unshipped
    $released = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($entry in $unshippedBefore) {
        if ($entry.StartsWith('*REMOVED*') -and -not $unshippedAfter.Contains($entry)) { [void]$released.Add($entry.Substring(9)) }
    }
    # The files of one target framework (PublicAPI/net472) share the removals listed in the package's own file.
    if ($project -match '^(?<package>.+)/PublicAPI/[^/]+$') {
        foreach ($entry in (Get-Lines $Base "$($Matches.package)/PublicAPI.Unshipped.txt")) {
            if ($entry.StartsWith('*REMOVED*')) { [void]$released.Add($entry.Substring(9)) }
        }
    }
    foreach ($entry in $shippedBefore) {
        if (-not $shippedAfter.Contains($entry) -and -not $released.Contains($entry) -and -not $entry.StartsWith('*REMOVED*')) {
            $breaking.Add([pscustomobject]@{ Project = $project; Api = $entry })
        }
    }
    foreach ($entry in $unshippedAfter) {
        if ($entry.StartsWith('*REMOVED*') -and -not $unshippedBefore.Contains($entry)) { $breaking.Add([pscustomobject]@{ Project = $project; Api = $entry.Substring(9) }) }
    }
    # The API itself: shipped and unshipped lines, less the removed ones. Moving lines between the
    # files or reordering them leaves it the same.
    $before = Get-Api $shippedBefore @($unshippedBefore)
    $after = Get-Api @($shippedAfter) $unshippedAfter
    if (-not $before.SetEquals($after)) { $apiChanged.Add($project) }
    foreach ($entry in $after) { if (-not $before.Contains($entry)) { $added[$entry] = @($added.ContainsKey($entry) ? $added[$entry] : @()) + $project } }
}
# Projects are Sources/<package>, for every target framework, or Sources/<package>/PublicAPI/<framework>.
function Test-Moved($Removal) {
    if (-not $added.ContainsKey($Removal.Api)) { return $false }
    $package, $framework = $Removal.Project -split '/PublicAPI/', 2
    foreach ($project in $added[$Removal.Api]) {
        $newPackage, $newFramework = $project -split '/PublicAPI/', 2
        if ($newPackage -cne $package -and (-not $newFramework -or $newFramework -ceq $framework)) { return $true }
    }
    $false
}
$moved = @($breaking | Where-Object { Test-Moved $_ })
if ($moved.Count) { Write-Host "$($moved.Count) API entries moved from $(@($moved.Project | Sort-Object -Unique) -join ', ') to another package." }
$breaking = @($breaking | Where-Object { -not (Test-Moved $_) } | ForEach-Object { "$($_.Project): $($_.Api)" })

$readme = 'Build/Changes/README.md'
$problems = [System.Collections.Generic.List[string]]::new()
if ($apiChanged.Count -eq 0) {
    Write-Host 'The public API files changed, but the API is the same (lines moved to Shipped or reordered).'
    return
}
if ($changeFiles.Count -eq 0 -and -not $SkipChangeFile) {
    $problems.Add(@"
The public API of $($apiChanged -join ', ') changed, but the pull request adds no change file.
Add Build/Changes/unreleased/<short-name>.json describing the change for users, for example:

  {
    "kind": "added",
    "packages": ["OfficeIMO.Word"],
    "description": "WordTable.AutoFit() fits the table to its contents.",
    "pr": 1234
  }

kind is added, changed, fixed, removed or performance. If the change is internal (test-only API surface,
an analyzer baseline reset), add the no-changelog label instead. See $readme.
"@)
}
if ($breaking.Count) {
    $referenced = @(foreach ($path in $changeFiles) {
            $data = Get-Content -LiteralPath (Join-Path $RepositoryRoot $path) -Raw | ConvertFrom-Json -NoEnumerate
            if ($data -is [System.Management.Automation.PSCustomObject] -and $data.PSObject.Properties['breaking'] -and @($data.breaking).Count) { $path }
        })
    if ($referenced.Count -eq 0) {
        $shown = @($breaking | Select-Object -First 10) -join "`n  "
        $more = if ($breaking.Count -gt 10) { "`n  ... and $($breaking.Count - 10) more" } else { '' }
        $problems.Add(@"
The pull request removes or changes shipped API, which breaks code written for the last release:
  $shown$more
Describe how to update that code:
1. Add an entry to the area file in Build/ApiMap/<major.minor>/ (for example Build/ApiMap/4.0/word.json)
   with an id, a title, an action and the replacement; Build/ApiMap/README.md lists the fields.
2. List it under "breaking" in the pull request's change file in Build/Changes/unreleased/, for example:

  {
    "kind": "changed",
    "packages": ["OfficeIMO.Word"],
    "description": "WordTable.SetWidth() is WordTable.Width().",
    "breaking": ["word/word-table-width"]
  }

The no-changelog label does not cover breaking changes. See $readme.
"@)
    }
}
if ($problems.Count) {
    if ($env:GITHUB_ACTIONS) { foreach ($problem in $problems) { Write-Host "::error title=Changelog::$($problem -replace '%', '%25' -replace "`r?`n", '%0A')" } }
    Write-Host ($problems -join "`n`n")
    exit 1
}
$summary = if ($breaking.Count) { "breaking, with upgrade notes" } elseif ($changeFiles.Count) { 'with a change file' } else { 'internal (no-changelog)' }
Write-Host "The public API of $($apiChanged -join ', ') changed: $summary."
