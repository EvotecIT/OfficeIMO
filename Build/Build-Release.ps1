<#
.SYNOPSIS
Builds or publishes OfficeIMO and PSWriteOffice as one coordinated release.
.DESCRIPTION
The native PowerForge pipeline builds packages before the module, synchronizes
their version, and publishes NuGet before PowerShell Gallery and GitHub.
ResumeIncompleteRelease reuses the shared publisher's release checkpoint.
Publish first checks that every package declares and packs the notices for its
third-party material (Build/validate_third_party_notices.py), and stops before
anything is built or published when it does not. It then folds the unreleased
changes in Build/Changes into the release's changelog file (not with -JsonOnly), and after publishing
replaces the GitHub release notes with that changelog. Commit the changed
Build/Changes files with the release.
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
    # OfficeIMO.Word is the version anchor; every package and the module share its version.
    $releaseVersion = ([xml](Get-Content -LiteralPath "$PSScriptRoot/../Sources/OfficeIMO.Word/OfficeIMO.Word.csproj" -Raw)).Project.PropertyGroup.VersionPrefix |
        Where-Object { $_ } | Select-Object -First 1
    if (-not $releaseVersion) { throw 'OfficeIMO.Word.csproj has no VersionPrefix.' }
    $releaseNotesPath = Join-Path $PSScriptRoot "../Artefacts/ReleaseNotes/OfficeIMO-v$releaseVersion.md"
    try {
        & "$PSScriptRoot/Changes/Update-Changelog.ps1" -Release -Version $releaseVersion -NotesPath $releaseNotesPath -ErrorAction Stop | Out-Null
    } catch {
        throw "The changelog could not be prepared; nothing was published. $($_.Exception.Message)"
    }
}

& "$PSScriptRoot/Build-Module.ps1" @PSBoundParameters
if (-not $?) { throw 'The release build failed; the GitHub release notes were not changed.' }

if ($publishing) {
    $tag = "OfficeIMO-v$releaseVersion"
    if (Get-Command gh -CommandType Application -ErrorAction SilentlyContinue) {
        & gh release edit $tag --repo EvotecIT/OfficeIMO --notes-file $releaseNotesPath
        if ($LASTEXITCODE -ne 0) { Write-Warning "Could not update the notes of the $tag release. Paste $releaseNotesPath into it." }
    } else {
        Write-Warning "GitHub CLI not found. Paste $releaseNotesPath into the $tag release."
    }
}
