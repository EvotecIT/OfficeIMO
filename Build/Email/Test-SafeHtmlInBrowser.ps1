<#
.SYNOPSIS
Opens the safe HTML of attack samples in headless browsers and checks that nothing runs and nothing is requested.
.DESCRIPTION
The samples are Build/Email/SafeHtmlBrowser/samples.json and, when DomPurifyPath names it, the fixture file of DOMPurify
at the revision in the producer catalog. The pages come from 127.0.0.1. The browser gets a new empty profile, and the
only proxy it may use refuses and records every other request. Every sample also runs uncleaned, to show that the
check notices it. Playwright browsers have to be installed; nothing is downloaded.
#>
[CmdletBinding()]
param(
    [string] $DomPurifyPath,
    [ValidateSet('Chromium', 'Firefox')]
    [string[]] $Browser = @('Chromium'),
    [string] $OutputPath,
    [string] $ArtifactsPath
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$project = Join-Path $PSScriptRoot 'SafeHtmlBrowser'
if (-not $OutputPath) { $OutputPath = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-email-safe-html-' + [Guid]::NewGuid().ToString('N')) }
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (-not $ArtifactsPath) { $ArtifactsPath = Join-Path $OutputPath 'build' }
$ArtifactsPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArtifactsPath)

$options = @('--samples', (Join-Path $project 'samples.json'), '--output', $OutputPath, '--engines', ($Browser -join ','))
if ($DomPurifyPath) {
    $DomPurifyPath = (Resolve-Path -LiteralPath $DomPurifyPath).ProviderPath
    $catalog = Get-Content -Raw (Join-Path $PSScriptRoot '../../Sources/OfficeIMO.Email.Tests/Corpora/producer-corpora.json') | ConvertFrom-Json
    $fixture = ($catalog.sources | Where-Object id -eq 'dompurify').fixtures[0]
    if ((Get-FileHash -LiteralPath $DomPurifyPath -Algorithm SHA256).Hash -ne $fixture.sha256) { throw 'The DOMPurify file is not the one in the catalog.' }
    $options += '--dompurify', $DomPurifyPath
}
dotnet build $project -c Release --artifacts-path $ArtifactsPath -v q --nologo
if ($LASTEXITCODE -ne 0) { throw 'The browser check did not build.' }
dotnet (Join-Path $ArtifactsPath 'bin/OfficeIMO.Email.SafeHtmlBrowser/release/OfficeIMO.Email.SafeHtmlBrowser.dll') @options
if ($LASTEXITCODE -ne 0) { throw "The browser check failed. See $OutputPath." }
