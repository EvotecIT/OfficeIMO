<#
.SYNOPSIS
Unpacks an archive of the stand-alone officeimo program and converts documents with it.
.DESCRIPTION
Runs only on the platform the archive was built for. With -RequireSignature, every program file in a Windows archive
must carry a valid, timestamped signature from the certificate named in powerforge.native.json.
.EXAMPLE
./Build/Tool/Test-NativeTool.ps1 -Archive Artifacts/Tool/win-x64/officeimo-4.2.0-win-x64.zip
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $Archive,
    [switch] $RequireSignature
)
$ErrorActionPreference = 'Stop'
$file = Get-Item -LiteralPath $Archive
if ($file.Name -notmatch '^officeimo-(?<version>\d+\.\d+\.\d+)-(?<runtime>(win|linux)-(x64|arm64))\.zip$') {
    throw "$($file.Name) is not named officeimo-<version>-<runtime>.zip."
}
$version = $Matches.version
$windows = $Matches.runtime.StartsWith('win-')
# The space shows that the program copes with such a folder.
$folder = Join-Path ([IO.Path]::GetTempPath()) "officeimo native $([guid]::NewGuid().ToString('N').Substring(0, 8))"
$program = Join-Path $folder $(if ($windows) { 'officeimo.exe' } else { 'officeimo' })

function Invoke-OfficeImo {
    $output = & $program @args 2>&1
    if ($LASTEXITCODE -ne 0) { throw "officeimo $args ended with $LASTEXITCODE. $($output -join ' ')" }
    $output -join "`n"
}

New-Item -ItemType Directory -Path $folder | Out-Null
try {
    # unzip keeps the permission to run the program, as it does for a user.
    if ($windows) { Expand-Archive -LiteralPath $file.FullName -DestinationPath $folder }
    else {
        & unzip -q $file.FullName -d $folder
        if ($LASTEXITCODE -ne 0) { throw "unzip ended with $LASTEXITCODE." }
    }

    if ($RequireSignature) {
        if (-not $windows) { throw 'Only the Windows programs are signed.' }
        $config = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'powerforge.native.json') -Raw | ConvertFrom-Json
        $thumbprint = $config.SigningProfiles.'OfficeIMO.Windows'.Thumbprint
        foreach ($binary in Get-ChildItem -LiteralPath $folder -Recurse -File | Where-Object Extension -In '.exe', '.dll') {
            $signature = Get-AuthenticodeSignature -LiteralPath $binary.FullName
            if ($signature.Status -ne 'Valid') { throw "$($binary.Name) is not signed correctly: $($signature.Status)." }
            if ($signature.SignerCertificate.Thumbprint -ne $thumbprint) { throw "$($binary.Name) is signed with another certificate." }
            if (-not $signature.TimeStamperCertificate) { throw "The signature of $($binary.Name) has no timestamp." }
        }
    }

    foreach ($required in 'officeimo.cdx.json', 'licenses/OfficeIMO-MIT.txt', 'licenses/packages/PACKAGES.md') {
        if (-not (Test-Path -LiteralPath (Join-Path $folder $required) -PathType Leaf)) { throw "The archive has no $required." }
    }
    $components = Get-Content -LiteralPath (Join-Path $folder 'officeimo.cdx.json') -Raw | ConvertFrom-Json
    if ($components.metadata.component.version -ne $version) { throw 'The component list names another version.' }

    $reported = Invoke-OfficeImo --version
    if ($reported.Trim() -ne "OfficeIMO.Tool $version") { throw "The program reports '$reported' instead of $version." }

    Push-Location -LiteralPath $folder
    try {
        Set-Content -LiteralPath 'report.html' -Encoding utf8 -Value '<h1>Harbor report</h1><p>Seven boats arrived.</p><table><tr><td>Boats</td><td>7</td></tr></table>'
        Invoke-OfficeImo convert report.html report.pdf | Out-Null
        Invoke-OfficeImo convert report.html report.docx | Out-Null
        Invoke-OfficeImo convert report.docx from-word.pdf | Out-Null
        foreach ($pdf in 'report.pdf', 'from-word.pdf') {
            if ((Invoke-OfficeImo read $pdf --target markdown) -notmatch 'Seven boats arrived') { throw "The text is missing from $pdf." }
        }
    } finally { Pop-Location }
    Write-Host "$($file.Name) works."
} finally {
    Remove-Item -LiteralPath $folder -Recurse -Force
}
