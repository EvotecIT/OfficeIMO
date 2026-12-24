#Requires -Version 7.4

param(
    [Parameter(Mandatory)] [string] $WorkPath,
    [string] $PackageVersion = '0.0.0-ci.local',
    [string] $Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

$repo = Split-Path -Parent $PSScriptRoot
$workRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkPath)
$runPath = Join-Path $workRoot ("document-consumers-" + [Guid]::NewGuid().ToString('N'))
$feed = Join-Path $runPath 'feed'
$artifacts = Join-Path $runPath 'build'
$consumerPackages = Join-Path $runPath 'packages'
$configPath = Join-Path $runPath 'NuGet.Config'
New-Item -ItemType Directory -Path $feed | Out-Null
Write-Host "Document package evidence: $runPath"

$packageIds = @(
    'OfficeIMO.Core',
    'OfficeIMO.Json',
    'OfficeIMO.Yaml',
    'OfficeIMO.Toml',
    'OfficeIMO.Markdown',
    'OfficeIMO.Html.Core',
    'OfficeIMO.Html.AngleSharp',
    'OfficeIMO.Html',
    'OfficeIMO.Markdown.Html',
    'OfficeIMO.Pdf',
    'OfficeIMO.Markdown.Pdf',
    'OfficeIMO.Reader.Core',
    'OfficeIMO.OneNote',
    'OfficeIMO.OneNote.Markdown',
    'OfficeIMO.OneNote.Html',
    'OfficeIMO.OneNote.Pdf',
    'OfficeIMO.Reader.OneNote',
    'OfficeIMO.Jupyter',
    'OfficeIMO.Jupyter.Import',
    'OfficeIMO.Jupyter.Markdown',
    'OfficeIMO.Jupyter.Html',
    'OfficeIMO.Jupyter.Pdf',
    'OfficeIMO.Reader.Jupyter',
    'OfficeIMO.Opml',
    'OfficeIMO.Reader.Opml'
)

Push-Location -LiteralPath $repo
try {
    $solution = Join-Path $runPath 'DocumentPackages.slnx'
    $projects = $packageIds + @('OfficeIMO.Toml.SourceGeneration', 'OfficeIMO.Yaml.SourceGeneration')
    $solutionProjects = foreach ($id in $projects) {
        $project = (Join-Path $repo "Sources/$id/$id.csproj").Replace('\', '/')
        '  <Project Path="' + [Security.SecurityElement]::Escape($project) + '" />'
    }
    @('<Solution>') + $solutionProjects + '</Solution>' | Set-Content -LiteralPath $solution -Encoding utf8
    dotnet pack $solution --configuration $Configuration --artifacts-path $artifacts "-p:PackageOutputPath=$feed" "-p:PackageVersion=$PackageVersion"
    foreach ($id in $packageIds) {
        if (-not (Test-Path -LiteralPath (Join-Path $feed "$id.$PackageVersion.nupkg"))) {
            throw "$id did not produce the expected $PackageVersion package."
        }
    }

    $escapedFeed = [Security.SecurityElement]::Escape($feed)
    @"
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <packageSources>
    <clear />
    <add key="OfficeIMOLocal" value="$escapedFeed" />
    <add key="nuget.org" value="https://api.nuget.org/v3/index.json" />
  </packageSources>
  <packageSourceMapping>
    <packageSource key="OfficeIMOLocal">
      <package pattern="OfficeIMO" />
      <package pattern="OfficeIMO.*" />
    </packageSource>
    <packageSource key="nuget.org">
      <package pattern="*" />
    </packageSource>
  </packageSourceMapping>
</configuration>
"@ | Set-Content -LiteralPath $configPath -Encoding utf8

    $consumers = @(
        @{
            Path = 'Build/PackageSmoke/OfficeIMO.OneNote/OfficeIMO.OneNote.PackageSmoke.csproj'
            Properties = @('-p:EnableOfficeIMOOneNotePackageSmoke=true', "-p:OfficeIMOOneNotePackageVersion=$PackageVersion")
        },
        @{
            Path = 'Build/PackageSmoke/OfficeIMO.NotebookOpml/OfficeIMO.NotebookOpml.PackageSmoke.csproj'
            Properties = @("-p:OfficeIMODocumentPackageVersion=$PackageVersion")
        }
    )
    $frameworks = @('net10.0')
    if ($IsWindows) { $frameworks += 'net472' }
    $consumerBuild = Join-Path $runPath 'consumer-build'
    foreach ($consumer in $consumers) {
        $properties = $consumer.Properties
        dotnet restore $consumer.Path @properties --artifacts-path $consumerBuild --packages $consumerPackages --configfile $configPath --no-http-cache
        foreach ($framework in $frameworks) {
            dotnet run --project $consumer.Path @properties --configuration $Configuration --framework $framework --artifacts-path $consumerBuild --no-restore
        }
    }

    if (Test-Path -LiteralPath (Join-Path $consumerPackages 'officeimo.security')) {
        throw 'The ordinary document package consumers restored optional OfficeIMO.Security.'
    }
    $expectedFeed = (Resolve-Path -LiteralPath $feed).Path
    foreach ($id in $packageIds) {
        $metadataPath = Join-Path $consumerPackages "$($id.ToLowerInvariant())/$PackageVersion/.nupkg.metadata"
        $metadata = Get-Content -LiteralPath $metadataPath -Raw | ConvertFrom-Json
        if ($metadata.source -match '^https?://' -or
            (Resolve-Path -LiteralPath $metadata.source).Path -ne $expectedFeed) {
            throw "$id restored from '$($metadata.source)' instead of '$expectedFeed'."
        }
    }
} finally {
    Pop-Location
}
