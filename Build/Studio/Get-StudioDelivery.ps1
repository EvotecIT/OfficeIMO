<#
.SYNOPSIS
Finds the public Control delivery that holds the exact installers of a published or drafted Studio release.
.DESCRIPTION
The "latest" address on downloads.officeimo.com redirects to a permanent address that contains the delivery ID.
Returns the ID and, for each installer, its GitHub and permanent address, SHA-256 and size. Returns nothing when
the current delivery has another version or other bytes than the GitHub release. No sign-in is needed.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+$')][string] $Version,
    # Installers of the release as GitHub describes them: name, digest and browser_download_url. Read from GitHub when omitted.
    [object[]] $Assets
)
$ErrorActionPreference = 'Stop'
$delivery = $null
$artifacts = foreach ($architecture in 'x64', 'arm64') {
    $name = "OfficeIMO-Studio-$Version-win-$architecture.msi"
    $address = "https://downloads.officeimo.com/releases/officeimo-studio/latest/windows-$architecture-msi/download"
    $latest = Invoke-WebRequest $address -MaximumRedirection 0 -SkipHttpErrorCheck -ErrorAction SilentlyContinue -TimeoutSec 60
    if ($latest.StatusCode -eq 404) { return }
    $location = if ($latest.Headers.Location) { [uri]::new([uri] $address, "$($latest.Headers.Location)").AbsoluteUri }
    if ($latest.StatusCode -ne 307 -or
        $location -cnotmatch "^https://downloads\.officeimo\.com/releases/officeimo-studio/(rel-officeimo-studio-[a-z0-9-]+)/windows-$architecture-msi/download$") {
        throw "Unexpected answer from ${address}: $($latest.StatusCode)."
    }
    $id = $Matches[1]
    # One byte is enough to read the name, size and hash that Control recorded for the file.
    $file = Invoke-WebRequest $location -Headers @{ Range = 'bytes=0-0' } -MaximumRedirection 0 -TimeoutSec 60
    if ("$($file.Headers.'Content-Disposition')" -notmatch "filename=`"?$([regex]::Escape($name))`"?(;|$)") { return }

    if (-not $Assets) {
        $releases = & gh api 'repos/EvotecIT/OfficeIMO/releases?per_page=100'
        if ($LASTEXITCODE -ne 0) { throw 'Cannot read the Studio release.' }
        $Assets = @(($releases | ConvertFrom-Json | Where-Object tag_name -CEQ "Studio-v$Version").assets)
    }
    $asset = @($Assets | Where-Object name -CEQ $name)
    $sha256 = "$($file.Headers.'X-Artifact-Sha256')".ToUpperInvariant()
    if ($asset.Count -ne 1 -or $asset[0].digest -ne "sha256:$sha256" -or ($delivery -and $delivery -ne $id)) { return }
    $delivery = $id
    [ordered]@{
        sourceUrl = $asset[0].browser_download_url
        downloadUrl = $location
        sha256 = $sha256
        sizeBytes = [long] ("$($file.Headers.'Content-Range')" -split '/')[-1]
    }
}
[pscustomobject]@{ id = $delivery; artifacts = @($artifacts) }
