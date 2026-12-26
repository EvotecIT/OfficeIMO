<#
.SYNOPSIS
Writes the download addresses of the current Studio installers to Website/data/studio_installer_downloads.json.
.DESCRIPTION
Control serves the MSI installers from downloads.officeimo.com, where the Microsoft Store reads them too. The website
build runs this script, so a new Studio release needs no edit here. When Control does not serve the installers of the
newest release, or can't be reached, the list is empty and the page links the same files on GitHub.
#>
[CmdletBinding()]
param([string] $OutputPath = (Join-Path $PSScriptRoot '../data/studio_installer_downloads.json'))
$ErrorActionPreference = 'Stop'
$artifacts = @()
try {
    $headers = @{ Accept = 'application/vnd.github+json' }
    if ($env:GITHUB_TOKEN) { $headers.Authorization = "Bearer $env:GITHUB_TOKEN" }
    $releases = Invoke-RestMethod 'https://api.github.com/repos/EvotecIT/OfficeIMO/releases?per_page=100' -Headers $headers -TimeoutSec 60 -MaximumRetryCount 3 -RetryIntervalSec 5
    $release = $releases | Where-Object { -not $_.draft -and -not $_.prerelease -and $_.tag_name -cmatch '^Studio-v[0-9]+\.[0-9]+\.[0-9]+$' } |
        Sort-Object { [version] $_.tag_name.Substring(8) } | Select-Object -Last 1
    if ($release) {
        $delivery = & "$PSScriptRoot/../../Build/Studio/Get-StudioDelivery.ps1" -Version $release.tag_name.Substring(8) -Assets $release.assets
        if ($delivery) { $artifacts = @($delivery.artifacts) }
        else { Write-Warning "Control does not serve $($release.tag_name) yet, so the page links its GitHub files." }
    }
} catch {
    Write-Warning "The Control addresses of Studio could not be read, so the page links GitHub: $($_.Exception.Message)"
}
@{ artifacts = $artifacts } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $OutputPath -Encoding utf8NoBOM
Write-Host "Studio installers served by Control: $($artifacts.Count)."
