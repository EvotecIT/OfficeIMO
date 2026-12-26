<#
.SYNOPSIS
Uploads the signed Studio installers of a build to Control and makes them publicly downloadable.
.DESCRIPTION
Microsoft Store packages need a download URL that never changes, so Control serves the installers from
downloads.officeimo.com. Control's own release tool verifies the signatures, uploads a private preview and reads it
back; this script then promotes that release. The public "latest" address leads to the delivery ID, so the website
and the Store step find it without anyone copying it. Installers that are already public are not uploaded again.

Access comes from a profile that Control's tools keep protected for the current Windows user. The script never
sees the key. See "One-time setup" in Build/Studio/README.md.
#>
[CmdletBinding()]
param(
    # The checkout that built the installers, with its Artifacts folder.
    [Parameter(Mandatory)][string] $ProjectRoot,
    [Parameter(Mandatory)][ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+$')][string] $Version,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{40}$')][string] $SourceRevision,
    # A checkout of the Control tools.
    [Parameter(Mandatory)][string] $ControlRoot,
    [string] $ProfileName = 'officeimo-studio'
)
$ErrorActionPreference = 'Stop'

if (& "$PSScriptRoot/Get-StudioDelivery.ps1" -Version $Version) {
    Write-Host "Control already serves Studio $Version."
    return
}

$config = Get-Content -LiteralPath "$PSScriptRoot/control-release.json" -Raw | ConvertFrom-Json
$tools = Join-Path $ProjectRoot 'Artifacts/Studio/ControlTools'
$powerForge = Join-Path $tools 'powerforge.exe'
if (-not (Test-Path -LiteralPath $powerForge)) {
    & dotnet tool install PowerForge.Build --version $config.powerForgeVersion --tool-path $tools | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'PowerForge.Build installation failed.' }
}

$release = & (Join-Path $ControlRoot 'Build/Publish-ProductReleasePreview.ps1') -ProjectRoot $ProjectRoot `
    -ConfigurationPath 'Build/Studio/control-release.json' -SourceRevision $SourceRevision -PowerForgeToolPath $powerForge `
    -ProfileName $ProfileName -Reason "OfficeIMO Studio $Version" -Confirm:$false
if (-not $release.ReadBackVerified -or $release.Version -ne $Version -or $release.SourceRevision -ne $SourceRevision) {
    throw "Control did not confirm the upload of Studio $Version."
}

# Control's promotion command only knows licensed products, so this uses the client behind it.
Push-Location -LiteralPath $ControlRoot
try {
    & dotnet build Licensing.PowerShell/Licensing.PowerShell.csproj -c Release --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Building the Control tools failed.' }
} finally {
    Pop-Location
}
Import-Module (Join-Path $ControlRoot 'Licensing.PowerShell/bin/Release/net8.0/Licensing.PowerShell.dll')
$http = [System.Net.Http.HttpClient]::new()
try {
    $options = [Licensing.Admin.LicensingAdminProfileStore]::new($null, $null).LoadClientOptions($ProfileName)
    $client = [Licensing.Admin.LicensingAdminClient]::new($http, $options)
    $request = [Licensing.Core.LicensingProductReleasePromotionRequest]@{
        DefaultArtifactKey = $release.DefaultArtifactKey
        PublishPublicly = $true
        Reason = "OfficeIMO Studio $Version is published on GitHub."
    }
    $product = [Licensing.Core.ProductDistributionProfile]::new('OfficeIMO Studio', $config.product)
    $promoted = $client.PromoteProductReleaseSetAsync($product, $release.ReleaseId, $request, [Threading.CancellationToken]::None).GetAwaiter().GetResult()
    if (-not $promoted.Public -or $promoted.Channel -ne 'stable') { throw "Control did not make Studio $Version public." }
} finally {
    $http.Dispose()
}
if (-not (& "$PSScriptRoot/Get-StudioDelivery.ps1" -Version $Version)) {
    throw "downloads.officeimo.com does not serve Studio $Version yet. Run the release again."
}
Write-Host "Control serves Studio $Version as $($release.ReleaseId)."
