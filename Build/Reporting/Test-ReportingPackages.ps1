#Requires -Version 7.4
<#
.SYNOPSIS
Packs the reporting solution and runs a consumer outside the checkout with a private NuGet cache.
.DESCRIPTION
Use a new WorkPath. The optional saved order summary reads REPORTING_TEST_KEY as base64 from the
process environment. The test never writes the key. Native publishes an additional Windows x64 executable.
.EXAMPLE
./Build/Reporting/Test-ReportingPackages.ps1 -WorkPath D:/Scratch/reporting-check -Native
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $WorkPath,
    [string] $DependencySource = 'https://api.nuget.org/v3/index.json',
    [string] $OrderSummary,
    [string] $ReferenceDirectory,
    [switch] $Native
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$repo = (Resolve-Path "$PSScriptRoot/../..").Path
$work = [IO.Path]::GetFullPath($WorkPath, $PWD.Path)
if ((Test-Path -LiteralPath $work) -or $work.StartsWith($repo, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Choose a new directory outside the repository.'
}
$feed = Join-Path $work 'feed'
$consumer = Join-Path $work 'consumer'
$cache = Join-Path $work 'packages'
New-Item -ItemType Directory -Path $feed, $consumer | Out-Null
Copy-Item "$PSScriptRoot/Consumer/*.cs*" -Destination $consumer
Copy-Item "$repo/Sources/OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.rdlc" -Destination $consumer
dotnet pack "$repo/Build/Solutions/OfficeIMO.Reporting.slnf" -c Release -m:4 -o $feed
$packages = @(Get-ChildItem "$feed/OfficeIMO.Reporting*.nupkg")
if ($packages.Count -ne 9) { throw 'Expected nine reporting packages.' }
foreach ($package in $packages) {
    $archive = [IO.Compression.ZipFile]::OpenRead($package.FullName)
    try {
        $id = ($archive.Entries | Where-Object FullName -Like '*.nuspec').FullName -replace '\.nuspec$', ''
        $entries = @('README.md', 'OfficeIMO.png', "lib/net10.0/$id.dll", "lib/netstandard2.0/$id.dll")
        if ($IsWindows) { $entries += "lib/net472/$id.dll" }
        foreach ($entry in $entries) {
            if (!$archive.GetEntry($entry)) { throw "$id is missing $entry" }
        }
    } finally { $archive.Dispose() }
}
$local = [Security.SecurityElement]::Escape($feed)
$upstream = [Security.SecurityElement]::Escape($DependencySource)
@"
<configuration>
  <packageSources><clear/><add key="reports" value="$local"/><add key="dependencies" value="$upstream"/></packageSources>
  <packageSourceMapping>
    <packageSource key="reports"><package pattern="OfficeIMO.*"/></packageSource>
    <packageSource key="dependencies"><package pattern="*"/></packageSource>
  </packageSourceMapping>
</configuration>
"@ | Set-Content "$consumer/NuGet.Config"
$project = Join-Path $consumer 'Consumer.csproj'
$version = ([xml](Get-Content "$repo/Sources/OfficeIMO.Reporting/OfficeIMO.Reporting.csproj" -Raw)).Project.PropertyGroup.VersionPrefix
$properties = @("-p:RestorePackagesPath=$cache", "-p:ReportingVersion=$version")
dotnet build $project -c Release @properties
$inputs = @()
if ($OrderSummary) { $inputs = @((Resolve-Path -LiteralPath $OrderSummary).Path) }
dotnet "$consumer/bin/Release/net10.0/Consumer.dll" "$work/net10" @inputs
if ($ReferenceDirectory) {
    $reference = (Resolve-Path -LiteralPath $ReferenceDirectory).Path
    dotnet "$consumer/bin/Release/net10.0/Consumer.dll" --scenarios $reference "$work/scenarios/net10"
}
if ($IsWindows) {
    & "$consumer/bin/Release/net472/Consumer.exe" "$work/net472" @inputs
    if ($ReferenceDirectory) { & "$consumer/bin/Release/net472/Consumer.exe" --scenarios $reference "$work/scenarios/net472" }
}
if ($Native) {
    if (!$IsWindows) { throw 'The packaged native smoke targets Windows x64.' }
    dotnet publish $project -c Release -f net10.0 -r win-x64 @properties -p:TargetFrameworks=net10.0 -p:PublishAot=true -p:RuntimeFrameworkVersion=10.0.16 -p:TrimmerSingleWarn=false -o "$work/native"
    & "$work/native/Consumer.exe" "$work/win-x64" @inputs
    if ($ReferenceDirectory) { & "$work/native/Consumer.exe" --scenarios $reference "$work/scenarios/win-x64" }
}
