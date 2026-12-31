<#
.SYNOPSIS
Builds or publishes OfficeIMO and PSWriteOffice as one coordinated release.
.DESCRIPTION
The native PowerForge pipeline builds packages before the module, synchronizes
their version, and publishes NuGet before PowerShell Gallery and GitHub.
ResumeIncompleteRelease reuses the shared publisher's release checkpoint.
Before anything is built, Publish checks that every package declares and packs
the notices for its third-party material (Build/validate_third_party_notices.py)
and that the change files in Build/Changes are valid, and stops when they are not.
After the publisher reports the published release, it folds the unreleased
changes into the changelog file for the version the publisher resolved and
writes the GitHub release notes. Oversized notes link to the full changelog.
The complete Markdown remains under Artefacts/ReleaseNotes. Commit the changed Build/Changes
files with the release. Last, Publish adds the stand-alone officeimo programs with
Tool/Publish-NativeTool.ps1 and releases Studio from the same commit with
Studio/Publish-StudioRelease.ps1. -JsonOnly only writes the configuration.
.EXAMPLE
./Build/Build-Release.ps1
.EXAMPLE
./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true
#>
param(
    [ValidateSet('Documentation', 'Manifest', 'Build', 'Publish')]
    [string] $RunMode = 'Build',
    [bool] $SignModule = $false,
    [string] $StagingPath,
    [switch] $JsonOnly,
    [string] $JsonPath,
    [switch] $ResumeIncompleteRelease,
    [switch] $PassThru
)

# JsonOnly only writes the configuration, so it must not release changes or touch GitHub.
$publishing = $RunMode -eq 'Publish' -and -not $JsonOnly

if ($RunMode -eq 'Publish') {
    $python = Get-Command python3, python -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $python) {
        throw 'Python is required to check third-party notices before publishing.'
    }
    & $python.Source "$PSScriptRoot/validate_third_party_notices.py"
    if ($LASTEXITCODE -ne 0) {
        throw 'Packages do not declare or pack their third-party notices; nothing was published.'
    }
}

if ($publishing) {
    $notesFormatter = & "$PSScriptRoot/Changes/Get-GitHubReleaseNotesFormatter.ps1"
    # Fail before anything is built when a change file is invalid or its upgrade notes belong to another version.
    try {
        $expectedVersion = (Get-Content -LiteralPath "$PSScriptRoot/project.build.json" -Raw | ConvertFrom-Json).ExpectedVersion
        & "$PSScriptRoot/Changes/Update-Changelog.ps1" -UpcomingVersion $expectedVersion -ErrorAction Stop | Out-Null
    } catch {
        throw "The changelog is invalid; nothing was published. $($_.Exception.Message)"
    }
}

if (-not $publishing) {
    & "$PSScriptRoot/Build-Module.ps1" @PSBoundParameters
    return
}

# The publisher resolves the release version (4.1.X against the published history), so the
# changelog is filed under the version it reports, and only after it reports a published release.
$moduleParameters = @{} + $PSBoundParameters
$moduleParameters.PassThru = $true
$result = & "$PSScriptRoot/Build-Module.ps1" @moduleParameters | Where-Object { $_ -and $_.PSObject.Properties['PublishResults'] } | Select-Object -Last 1
if (-not $result) { throw 'The publisher returned no result; the changelog and GitHub release notes were not changed.' }
if ($PassThru) { $result }

$coordination = $result.ReleaseCoordinationResult
$releaseVersion = if ($coordination -and $coordination.ReleaseVersion) { $coordination.ReleaseVersion } else { $result.Plan.ResolvedVersion }
$gitHub = @($result.PublishResults | Where-Object { "$($_.Destination)" -eq 'GitHub' }) | Select-Object -Last 1
$published = if ($coordination -and $coordination.GitHub) { $coordination.GitHub.Succeeded } elseif ($gitHub) { $gitHub.Succeeded } else { $false }
if (-not $releaseVersion -or -not $published) {
    throw 'The publisher did not report a published GitHub release; the changelog and release notes were not changed.'
}
$tag = if ($gitHub -and $gitHub.TagName) { $gitHub.TagName } else { "OfficeIMO-v$releaseVersion" }

$releaseNotesPath = Join-Path $PSScriptRoot "../Artefacts/ReleaseNotes/$tag.md"
& "$PSScriptRoot/Changes/Update-Changelog.ps1" -Release -Version $releaseVersion -Tag $tag -NotesPath $releaseNotesPath -ErrorAction Stop | Out-Null
# Keep the complete generated Markdown for recovery and write a separate GitHub body.
$fullNotes = [IO.File]::ReadAllText($releaseNotesPath)
$gitHubNotes = $notesFormatter::Prepare($fullNotes, "https://officeimo.com/changelog/#$releaseVersion")
if ($gitHubNotes.Length -lt $fullNotes.Length) {
    $releaseNotesPath = [IO.Path]::ChangeExtension($releaseNotesPath, 'github.md')
    [IO.File]::WriteAllText($releaseNotesPath, $gitHubNotes, [Text.UTF8Encoding]::new($false))
}
if (Get-Command gh -CommandType Application -ErrorAction SilentlyContinue) {
    & gh release edit $tag --repo EvotecIT/OfficeIMO --notes-file $releaseNotesPath
    if ($LASTEXITCODE -ne 0) { Write-Warning "Could not update the notes of the $tag release. Paste $releaseNotesPath into it." }
} else {
    Write-Warning "GitHub CLI not found. Paste $releaseNotesPath into the $tag release."
}

Write-Host "The agent plugin and MCP Registry entry of $tag are published by GitHub once NuGet serves the packages, usually within an hour:"
Write-Host 'https://github.com/EvotecIT/OfficeIMO/actions/workflows/agent-plugin-release.yml'
Write-Host 'If that run fails, it opens an issue with the command to run it again.'

# The libraries are out at this point, so a later problem is reported with the command that continues the release.
try {
    & "$PSScriptRoot/Tool/Publish-NativeTool.ps1" -Tag $tag
} catch {
    Write-Error "$tag is published, but its stand-alone programs are not: $($_.Exception.Message) Continue with ./Build/Tool/Publish-NativeTool.ps1 -Tag $tag" -ErrorAction Continue
}
try {
    & "$PSScriptRoot/Studio/Publish-StudioRelease.ps1" -Source $tag
} catch {
    Write-Error "$tag is published, but Studio is not: $($_.Exception.Message) Continue with ./Build/Studio/Publish-StudioRelease.ps1 -Source $tag" -ErrorAction Continue
}
