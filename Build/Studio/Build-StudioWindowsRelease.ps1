<#
.SYNOPSIS
Builds the signed Windows packages of Studio, or drafts their GitHub release with -Publish.
.DESCRIPTION
Without -ReleaseVersion, PowerForge picks the version after the last one reserved by a
studio-msi/officeimo-studio/<version> tag. An actual build reserves its version with such a tag on the remote,
even when nothing is published. -Validate and -Plan change nothing.
Publish-StudioRelease.ps1 runs this script as part of a library release.
#>
param(
    [switch] $Validate,
    [switch] $Plan,
    [switch] $Publish,
    [ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+$')][string] $ReleaseVersion
)

$repositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$previousNuGetPackages = $env:NUGET_PACKAGES
$env:NUGET_PACKAGES = Join-Path $repositoryRoot '.nuget/packages'

$parameters = @{
    ConfigPath = Join-Path $PSScriptRoot 'powerforge.windows-release.json'
    ToolsOnly = $true
    Target = @('Studio.Windows')
    Runtimes = @('win-x64', 'win-arm64')
    ExitCode = $true
    ErrorAction = 'Stop'
}
if ($ReleaseVersion) { $parameters.ReleaseVersion = $ReleaseVersion }

try {
    Import-Module PSPublishModule -MinimumVersion 3.0.146 -Force -ErrorAction Stop
    if ($Publish -and -not $Validate -and -not $Plan) {
        if (-not (Get-Command Invoke-PowerForgeRelease).Parameters.ContainsKey('GitHubTokenFilePath')) {
            throw 'Update PSPublishModule before drafting Studio. Standalone tool drafts are required.'
        }
        # Reuse the repository release credential reference, never its contents.
        $project = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../project.build.json') -Raw | ConvertFrom-Json
        $parameters.GitHubTokenFilePath = $project.GitHubAccessTokenFilePath
        if (-not $parameters.GitHubTokenFilePath -or -not (Test-Path -LiteralPath $parameters.GitHubTokenFilePath -PathType Leaf)) {
            throw 'Configure GitHubAccessTokenFilePath in the release project before drafting Studio.'
        }
        $parameters.PublishToolGitHub = $true
    }
    if (-not $Validate -and -not $Plan) {
        & (Join-Path $PSScriptRoot 'Tesseract/Build-StudioTesseract.ps1')
    }
    Push-Location $repositoryRoot -ErrorAction Stop
    try {
        if ($Validate) {
            Invoke-PowerForgeRelease @parameters -Validate
            return
        }
        # The version is known only after PowerForge has read the reserved ones, so a plan always comes first.
        $planned = Invoke-PowerForgeRelease @parameters -Plan
        if ($Plan) { return $planned }

        $versions = @($planned.DotNetToolPlan.MsiVersions.Values.Version | Sort-Object -Unique)
        if ($versions.Count -ne 1) { throw "Expected one Studio version for both installers, found '$($versions -join ', ')'." }
        $parameters.ReleaseVersion = $versions[0]
        Invoke-PowerForgeRelease @parameters
    } finally {
        Pop-Location
    }
} finally {
    $env:NUGET_PACKAGES = $previousNuGetPackages
}
