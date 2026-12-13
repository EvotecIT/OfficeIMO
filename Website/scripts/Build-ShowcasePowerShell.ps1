<#
.SYNOPSIS
Runs the PowerShell version of each C# showcase walkthrough and publishes its document and picture.
.DESCRIPTION
A card in data/showcase.json names its script under `powershell.source_path`. The script runs unchanged in an empty
folder with the PSWriteOffice module of this checkout, and the picture is rendered from the file it wrote, so the code,
the download and the picture on a walkthrough always belong together. Run it after changing a script, then review the
pictures and run Sync-ShowcaseWalkthroughs.ps1.
.PARAMETER ExampleId
Limits the run to these cards.
.PARAMETER OutputRoot
Writes to another folder instead of the published downloads, without touching tracked files. The example runner's
--showcase-powershell switch uses it to fill the Documents folder for a full Build-ShowcaseEvidence.ps1 run.
.PARAMETER Configuration
The module build that runs the scripts.
#>
[CmdletBinding()]
param(
    [string[]] $ExampleId = @(),
    [string] $OutputRoot = '',
    [ValidateSet('Debug', 'Release')][string] $Configuration = 'Debug'
)

$ErrorActionPreference = 'Stop'
$websiteRoot = Split-Path -Parent $PSScriptRoot
$repoRoot = Split-Path -Parent $websiteRoot
. (Join-Path $PSScriptRoot 'ShowcaseEvidence.Helpers.ps1')
$publish = -not $OutputRoot
if ($publish) { $OutputRoot = Join-Path $websiteRoot 'static/downloads/showcase/workflows' }
$OutputRoot = [IO.Path]::GetFullPath($OutputRoot, $PWD.Path)
Invoke-ShowcaseDotNet @('build', (Join-Path $repoRoot 'PowerShell/PSWriteOffice/Sources/PSWriteOffice/PSWriteOffice.csproj'), '-c', $Configuration, '-f', 'net10.0', '--nologo', '-v', 'quiet')
$env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION = $Configuration
Import-Module (Join-Path $repoRoot 'PowerShell/PSWriteOffice/PSWriteOffice.psd1') -Force

function Get-WebpSize([string] $Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    switch ([Text.Encoding]::ASCII.GetString($bytes, 12, 4)) {
        'VP8L' {
            $bits = [BitConverter]::ToUInt32($bytes, 21)
            return @{ Width = [int](($bits -band 0x3FFF) + 1); Height = [int]((($bits -shr 14) -band 0x3FFF) + 1) }
        }
        'VP8X' {
            return @{
                Width = 1 + $bytes[24] + 256 * $bytes[25] + 65536 * $bytes[26]
                Height = 1 + $bytes[27] + 256 * $bytes[28] + 65536 * $bytes[29]
            }
        }
        default { throw "Unexpected WebP encoding: $Path" }
    }
}

$catalogPath = Join-Path $websiteRoot 'data/showcase.json'
$catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json -Depth 40
$cards = @($catalog.cards | Where-Object powershell | Where-Object { -not $ExampleId.Count -or $_.id -cin $ExampleId })
$unknown = @($ExampleId | Where-Object { $_ -cnotin $cards.id })
if ($unknown.Count) { throw "No PowerShell version is declared for: $($unknown -join ', ')" }

$workRoot = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-showcase-' + [guid]::NewGuid().ToString('N'))
try {
    foreach ($card in $cards) {
        $folder = (New-Item -ItemType Directory -Path (Join-Path $workRoot $card.id) -Force).FullName
        $script = Resolve-ShowcasePath $repoRoot $card.powershell.source_path
        Push-Location -LiteralPath $folder
        try { & $script | Out-Null } finally { Pop-Location }

        $document = Join-Path $folder $card.powershell.file_name
        if (-not (Test-Path -LiteralPath $document -PathType Leaf)) { throw "'$($card.id)' did not write $($card.powershell.file_name)." }
        # These formats have no picture export of their own, so their pictures come from a PDF of the same file.
        $pages = $document
        if ([IO.Path]::GetExtension($document) -in '.md', '.html', '.odt', '.rtf') {
            $pages = Join-Path $folder 'preview.pdf'
            $options = @{}
            if ([IO.Path]::GetExtension($document) -eq '.md') { $options.Options = New-OfficeMarkdownPdfOptions -Theme Modern }
            $null = Convert-OfficeDocument -Path $document -OutputPath $pages @options
        }
        $target = (New-Item -ItemType Directory -Path (Join-Path $OutputRoot $card.id) -Force).FullName
        $picture = @{ Path = $pages; OutputPath = Join-Path $target 'powershell.webp' }
        switch ([IO.Path]::GetExtension($pages)) {
            '.xlsx' { $picture.Sheet = 1; $picture.Scale = 1.5; $picture.Options = New-OfficeExcelImageOptions -ShowGridlines:$false }
            '.vsdx' { }
            default { $picture.Page = 1 }
        }
        $null = Export-OfficeDocumentImage @picture
        Copy-Item -LiteralPath $document -Destination (Join-Path $target "powershell$([IO.Path]::GetExtension($document))") -Force

        # The gallery reserves the picture's space, so its size is written back to the catalog.
        $size = Get-WebpSize $picture.OutputPath
        $card.powershell.image_width = $size.Width
        $card.powershell.image_height = $size.Height
        Write-Host "$($card.id): $($size.Width)x$($size.Height), $([math]::Round((Get-Item -LiteralPath $picture.OutputPath).Length / 1KB)) KB"
    }
} finally {
    if (Test-Path -LiteralPath $workRoot) { Remove-Item -LiteralPath $workRoot -Recurse -Force }
}

if ($publish) {
    [IO.File]::WriteAllText($catalogPath, ($catalog | ConvertTo-Json -Depth 40).Replace("`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
    & (Join-Path $PSScriptRoot 'Build-ShowcaseEvidence.ps1') -ManifestOnly
}
