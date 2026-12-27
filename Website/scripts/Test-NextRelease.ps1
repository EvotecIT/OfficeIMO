#!/usr/bin/env pwsh
<#
.SYNOPSIS
Checks that the next release needs no website change.
.DESCRIPTION
Raises the version and folds the release notes in a temporary checkout of the current commit, the way a release does,
and changes nothing else. Then it builds the website data and runs the website checks that depend on a version. A
failure means that a published release would stop the website build. It needs no .NET build and takes about a minute.
.PARAMETER Version
The version to try: by default the version of the newest upgrade notes when they are for a later release, else the
next minor version.
.PARAMETER WorkRoot
A folder for the temporary checkout.
.EXAMPLE
./Website/scripts/Test-NextRelease.ps1 -Version 4.1.1
#>
[CmdletBinding()]
param(
    [version] $Version,
    [string] $WorkRoot = [IO.Path]::GetTempPath()
)

$ErrorActionPreference = 'Stop'
$repository = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$current = [version] ([regex]::Match([IO.File]::ReadAllText((Join-Path $repository 'Sources/OfficeIMO.Word/OfficeIMO.Word.csproj')), '<VersionPrefix>([\d.]+)</VersionPrefix>').Groups[1].Value)
if (-not $Version) {
    $upgradeNotes = Get-ChildItem -LiteralPath (Join-Path $repository 'Build/ApiMap') -Directory | Where-Object Name -Match '^\d+\.\d+$' |
        ForEach-Object { [version] "$($_.Name).0" } | Sort-Object | Select-Object -Last 1
    $Version = if ($upgradeNotes -gt $current) { $upgradeNotes } else { [version]::new($current.Major, $current.Minor + 1, 0) }
}
if ($Version -le $current) { throw "The checkout already has version $current. Pass a later -Version." }

function Set-Text([string] $Path, [string] $Pattern) {
    $text = [IO.File]::ReadAllText($Path)
    $updated = [regex]::Replace($text, $Pattern, "$Version")
    if ($updated -ceq $text) { throw "The version was not raised in $Path." }
    [IO.File]::WriteAllText($Path, $updated)
}

$copy = Join-Path (Resolve-Path -LiteralPath $WorkRoot).Path ('officeimo-next-release-' + [guid]::NewGuid().ToString('N'))
try {
    & git -C $repository worktree add --quiet --detach $copy HEAD
    if ($LASTEXITCODE -ne 0) { throw 'Could not create the temporary checkout.' }

    # The files a release writes: project versions, the module manifest and the version bindings.
    $escaped = [regex]::Escape("$current")
    foreach ($project in & git -C $copy grep -l --fixed-strings "<VersionPrefix>$current</VersionPrefix>" -- '*.csproj' '*.props') {
        Set-Text (Join-Path $copy $project) "(?<=<VersionPrefix>)$escaped(?=</VersionPrefix>)"
    }
    Set-Text (Join-Path $copy 'PowerShell/PSWriteOffice/PSWriteOffice.psd1') "(?<=(?m:^)\s*ModuleVersion\s*=\s*')$escaped(?=')"
    foreach ($binding in (Get-Content -LiteralPath (Join-Path $copy 'Build/project.build.json') -Raw | ConvertFrom-Json).VersionBindings) {
        Set-Text (Join-Path $copy $binding.Path) $binding.Pattern
    }
    & (Join-Path $copy 'Build/Changes/Update-Changelog.ps1') -Release -Version "$Version" -NotesPath (Join-Path $copy 'Artefacts/release-notes.md') | Out-Null

    # Each group needs the output of the one before it.
    $groups = @(
        @('Sync-PSWriteOfficeApiDocs.ps1 -GuidesOnly'),
        # Counts the documentation pages, so it needs the guides.
        @("../../Build/Test-AotProjectCoverage.ps1 -JsonOutputPath '$($copy.Replace("'", "''"))/Website/static/data/aot-compatibility.json'",
            'Build-Releases.ps1', 'Test-AgentIntegrations.ps1', 'Test-ShowcaseGenerationEvidence.ps1'),
        @('Build-CapabilityCatalog.ps1'),
        @('Test-CapabilityClaims.ps1', 'Build-ApiCrossLinks.ps1'),
        @('Sync-ReferenceNavigation.ps1'),
        @('Test-DocumentationContracts.ps1')
    )
    $failed = @(foreach ($group in $groups) {
        $results = @($group | ForEach-Object -Parallel {
            $output = & pwsh -NoProfile -WorkingDirectory (Join-Path $using:copy 'Website/scripts') -Command "`$PSStyle.OutputRendering = 'PlainText'; ./$_" 2>&1
            [pscustomobject]@{ Script = $_; Failed = $LASTEXITCODE -ne 0; Output = $output | Out-String }
        } -ThrottleLimit 4)
        foreach ($result in $results) { Write-Host "$(if ($result.Failed) { 'FAILED' } else { 'passed' })  $($result.Script)" }
        $results | Where-Object Failed
        if ($results.Failed -contains $true) { break }
    })
    foreach ($result in $failed) { Write-Host "`n$($result.Script)`n$($result.Output)" }
    if ($failed.Count -gt 0) { throw "Releasing $Version would stop the website build: $($failed.Script -join ', ') failed." }

    $releases = [IO.File]::ReadAllText((Join-Path $copy 'Website/data/releases.json'))
    if (-not $releases.Contains("`"$Version`"")) { throw "The release notes page does not list $Version." }
    Write-Host "Releasing $Version needs no website change."
} finally {
    if (Test-Path -LiteralPath $copy) { & git -C $repository worktree remove --force $copy }
}
