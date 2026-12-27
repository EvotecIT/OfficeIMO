<#
.SYNOPSIS
Runs the C# programs of the PDF samples and publishes their PDFs and page pictures.
.DESCRIPTION
A card with `collection: pdf-samples` in data/showcase.json names its program in Build/DocumentationExamples/PdfGallery.
Build/Test-DocsCodeExamples.ps1 compiles and runs that program unchanged, and the pictures are rendered from the PDF it
wrote, so the code, the download and the pictures always belong together. Sync-ShowcaseWalkthroughs.ps1 fails when a
program changed afterwards. Needs pdftocairo and cwebp. Review the pictures afterwards.
The files also go to the example runner's Documents folder, where a full Build-ShowcaseEvidence.ps1 run reads them.
.PARAMETER ExampleId
Limits the run to these cards.
.PARAMETER WorkRoot
Folder for the generated project and build output. Defaults to a folder under the system temp directory.
#>
[CmdletBinding()]
param(
    [string[]] $ExampleId = @(),
    [string] $WorkRoot = (Join-Path ([IO.Path]::GetTempPath()) 'officeimo-docs-examples')
)

$ErrorActionPreference = 'Stop'
$websiteRoot = Split-Path -Parent $PSScriptRoot
$repoRoot = Split-Path -Parent $websiteRoot
. (Join-Path $PSScriptRoot 'ShowcaseEvidence.Helpers.ps1')
. (Join-Path $PSScriptRoot 'ShowcasePowerShell.Helpers.ps1')
$renderer = (Get-Command 'pdftocairo' -ErrorAction Stop).Source
$encoder = (Get-Command 'cwebp' -ErrorAction Stop).Source

$catalogPath = Join-Path $websiteRoot 'data/showcase.json'
$catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json -Depth 40
$cards = @($catalog.cards | Where-Object { $_.collection -ceq 'pdf-samples' -and (-not $ExampleId.Count -or $_.id -cin $ExampleId) })
$unknown = @($ExampleId | Where-Object { $_ -cnotin $cards.id })
if ($unknown.Count) { throw "Not a PDF sample: $($unknown -join ', ')" }

$hashes = @{}
foreach ($card in $cards) { $hashes[$card.id] = Get-ShowcaseScriptHash (Resolve-ShowcasePath $repoRoot $card.source_path) }
& (Join-Path $repoRoot 'Build/Test-DocsCodeExamples.ps1') -WorkRoot $WorkRoot -Path @($cards | ForEach-Object { Resolve-ShowcasePath $repoRoot $_.source_path })

foreach ($card in $cards) {
    if ((Get-ShowcaseScriptHash (Resolve-ShowcasePath $repoRoot $card.source_path)) -cne $hashes[$card.id]) {
        throw "'$($card.id)' changed while it ran. Run this script again."
    }
    $target = (New-Item -ItemType Directory -Path (Join-Path $repoRoot "Sources/OfficeIMO.Examples/bin/Debug/net10.0/Documents/Workflows/$($card.id)") -Force).FullName
    $written = Join-Path $WorkRoot "pictures/$($card.id)/$($card.id)"
    $document = Join-Path $target 'example.pdf'
    Copy-Item -LiteralPath "$written.pdf" -Destination $document -Force
    if (Test-Path -LiteralPath "$written.xml") { Copy-Item -LiteralPath "$written.xml" -Destination (Join-Path $target 'example.xml') -Force }

    foreach ($preview in $card.previews) {
        # preview.webp is page 1, page-4.webp is page 4.
        $page = if ($preview.url -match '/page-(\d+)\.webp$') { [int] $Matches[1] } else { 1 }
        $picture = Join-Path $target ([IO.Path]::GetFileName($preview.url))
        $png = [IO.Path]::ChangeExtension($picture, '.png')
        # Lossless WebP is smaller than PNG, so a page can be large enough to read.
        & $renderer '-f' $page '-l' $page '-singlefile' '-png' '-scale-to' '1600' $document $png.Substring(0, $png.Length - 4)
        if ($LASTEXITCODE -ne 0) { throw "Could not render page $page of '$($card.id)'." }
        & $encoder '-quiet' '-lossless' '-m' '6' $png '-o' $picture
        if ($LASTEXITCODE -ne 0) { throw "Could not write $picture." }
        Remove-Item -LiteralPath $png
    }
    $card | Add-Member -NotePropertyName source_sha256 -NotePropertyValue $hashes[$card.id] -Force
}

[IO.File]::WriteAllText($catalogPath, ($catalog | ConvertTo-Json -Depth 40).Replace("`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
& (Join-Path $PSScriptRoot 'Build-ShowcaseEvidence.ps1') -SkipGeneration -ExampleId $cards.id
