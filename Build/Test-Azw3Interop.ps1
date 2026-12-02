<#
.SYNOPSIS
    Reopen an OfficeIMO AZW3 with Calibre and retain evidence for comparison.
.PARAMETER Azw3Path
    Path of the AZW3 written by OfficeIMO.
.PARAMETER EvidenceDirectory
    A new directory for the Calibre metadata, conversion log and reopened EPUB.
.PARAMETER CalibreDirectory
    Optional directory containing ebook-meta and ebook-convert. By default they are resolved from PATH.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $Azw3Path,
    [Parameter(Mandatory)][string] $EvidenceDirectory,
    [string] $CalibreDirectory
)

$ErrorActionPreference = 'Stop'
$source = Get-Item -LiteralPath $Azw3Path
if ($source.PSIsContainer -or $source.Extension -ne '.azw3') {
    throw 'Select an AZW3 file.'
}
if (Test-Path -LiteralPath $EvidenceDirectory) {
    throw 'Select a new evidence directory.'
}

function Get-CalibreApplication([string] $Name) {
    $application = if ($CalibreDirectory) {
        Join-Path $CalibreDirectory $Name
    } else {
        $Name
    }
    (Get-Command -Name $application -CommandType Application -ErrorAction Stop | Select-Object -First 1).Source
}

$metadataTool = Get-CalibreApplication 'ebook-meta'
$conversionTool = Get-CalibreApplication 'ebook-convert'
$evidence = New-Item -Path $EvidenceDirectory -ItemType Directory
$metadata = Join-Path $evidence.FullName 'metadata.txt'
$reopened = Join-Path $evidence.FullName 'reopened.epub'
$log = Join-Path $evidence.FullName 'conversion.txt'

& $metadataTool --version | Set-Content -LiteralPath $metadata -Encoding utf8
if ($LASTEXITCODE -ne 0) { throw 'Calibre version query failed.' }
& $metadataTool $source.FullName | Add-Content -LiteralPath $metadata -Encoding utf8
if ($LASTEXITCODE -ne 0) { throw 'Calibre could not read AZW3 metadata.' }
& $conversionTool $source.FullName $reopened | Set-Content -LiteralPath $log -Encoding utf8
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $reopened -PathType Leaf)) {
    throw 'Calibre could not reopen the AZW3 as EPUB.'
}
Get-FileHash -LiteralPath $source.FullName, $reopened -Algorithm SHA256 |
    Select-Object Hash, Path | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $evidence.FullName 'hashes.json') -Encoding utf8
Write-Output $evidence.FullName
