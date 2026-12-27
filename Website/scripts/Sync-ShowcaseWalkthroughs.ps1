[CmdletBinding()]
param([switch] $Check)

$ErrorActionPreference = 'Stop'
$websiteRoot = Split-Path -Parent $PSScriptRoot
$repoRoot = Split-Path -Parent $websiteRoot
. (Join-Path $PSScriptRoot 'ShowcaseEvidence.Helpers.ps1')
. (Join-Path $PSScriptRoot 'ShowcasePowerShell.Helpers.ps1')
$catalogPath = Join-Path $websiteRoot 'data/showcase.json'
$catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json -Depth 40

# A changed PowerShell walkthrough needs a new document and picture, or its page would show code that did not write them.
$changed = @($catalog.cards | Where-Object powershell | Where-Object {
    $_.powershell.source_sha256 -cne (Get-ShowcaseScriptHash (Resolve-ShowcasePath $repoRoot $_.powershell.source_path))
})
if ($changed.Count) {
    if ($Check) { throw "These PowerShell walkthroughs changed after their document was written: $($changed.id -join ', '). Run Sync-ShowcaseWalkthroughs.ps1." }
    # The build publishes both files, updates the evidence and runs this script again.
    & (Join-Path $PSScriptRoot 'Build-ShowcasePowerShell.ps1') -ExampleId $changed.id
    return
}

foreach ($card in $catalog.cards | Where-Object { Test-ShowcasePdfSample $_ }) {
    $samplePath = Resolve-ShowcasePath $repoRoot $card.source_path
    if ($card.source_sha256 -cne (Get-ShowcaseScriptHash $samplePath)) {
        throw "The PDF of '$($card.id)' was written by other code. Run Build-ShowcaseEvidence.ps1 -ExampleId $($card.id)."
    }
    # The page lists the packages that the first lines of the program name.
    $packages = @([regex]::Matches([IO.File]::ReadAllText($samplePath), '(?m)^// dotnet add package (\S+)') | ForEach-Object { $_.Groups[1].Value })
    if (-not $packages.Count -or ($card.packages -join ' ') -cne ($packages -join ' ')) {
        throw "List the packages of '$($card.id)' as its code does: $($packages -join ', ')."
    }
}

$cards = @($catalog.cards | Where-Object walkthrough_url)
$sources = [ordered]@{}
$browserCatalog = Get-Content -LiteralPath (Join-Path $websiteRoot 'data/browser_tools.json') -Raw | ConvertFrom-Json -Depth 40
$browserLinks = [ordered]@{}
$expected = [ordered]@{}
$pageRoot = Join-Path $websiteRoot 'content/showcase-examples'

# The gallery reserves each picture's space, so the catalog repeats the size of the file it shows.
function Get-PictureSize([string] $Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    if ([Text.Encoding]::ASCII.GetString($bytes, 1, 3) -ceq 'PNG') {
        return @{
            Width = 16777216 * $bytes[16] + 65536 * $bytes[17] + 256 * $bytes[18] + $bytes[19]
            Height = 16777216 * $bytes[20] + 65536 * $bytes[21] + 256 * $bytes[22] + $bytes[23]
        }
    }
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
        default { throw "Unexpected picture encoding: $Path" }
    }
}

$resized = [Collections.Generic.List[string]]::new()
foreach ($card in $catalog.cards) {
    $pictures = @(
        [pscustomobject]@{ Url = $card.image; Owner = $card; Width = 'image_width'; Height = 'image_height' }
        foreach ($preview in $card.previews) { [pscustomobject]@{ Url = $preview.url; Owner = $preview; Width = 'width'; Height = 'height' } }
        if ($card.powershell) { [pscustomobject]@{ Url = $card.powershell.image; Owner = $card.powershell; Width = 'image_width'; Height = 'image_height' } }
    )
    foreach ($picture in $pictures | Where-Object { $_.Url -match '^/downloads/showcase/.+\.(png|webp)$' -and $_.Owner.PSObject.Properties[$_.Width] }) {
        $size = Get-PictureSize (Resolve-ShowcasePath (Join-Path $websiteRoot 'static') $picture.Url.TrimStart('/'))
        if ($picture.Owner.($picture.Width) -eq $size.Width -and $picture.Owner.($picture.Height) -eq $size.Height) { continue }
        $picture.Owner.($picture.Width) = $size.Width
        $picture.Owner.($picture.Height) = $size.Height
        $resized.Add($picture.Url)
    }
}
if ($resized.Count) {
    if ($Check) { throw "data/showcase.json has the wrong size for: $($resized -join ', '). Run Sync-ShowcaseWalkthroughs.ps1." }
    [IO.File]::WriteAllText($catalogPath, ($catalog | ConvertTo-Json -Depth 40).Replace("`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
}

foreach ($card in $catalog.cards) {
    $expectedLanguage = switch ([IO.Path]::GetExtension($card.source_path).ToLowerInvariant()) {
        '.cs' { 'csharp' }
        '.ps1' { 'powershell' }
        default { throw "Unsupported source language on '$($card.id)': $($card.source_path)" }
    }
    if ($card.source_language -cne $expectedLanguage -or $card.source_language -cnotin @($catalog.source_languages.id)) {
        throw "Source language must match the generating file on '$($card.id)'."
    }
    $expectedLanguages = @($expectedLanguage) + @(if ($card.powershell) { 'powershell' })
    if (($card.languages -join ' ') -cne ($expectedLanguages -join ' ')) {
        throw "The languages on '$($card.id)' must list the code it shows: $($expectedLanguages -join ', ')."
    }
    if ($expectedLanguage -eq 'powershell') {
        $scriptFileName = [IO.Path]::GetFileName($card.source_path)
        if ([IO.Path]::GetFileName($card.source_url) -cne "$scriptFileName.txt" -or
            -not $card.run_command.StartsWith("pwsh -NoProfile -File ./$scriptFileName ", [StringComparison]::Ordinal)) {
            throw "PowerShell example '$($card.id)' source evidence must match its generating script and internal reproduction command."
        }
    }
}

foreach ($card in $cards) {
    if ($card.id -cnotmatch '^[a-z0-9]+(?:-[a-z0-9]+)*$' -or $sources.Contains($card.id)) {
        throw "Invalid or duplicate showcase walkthrough id: $($card.id)"
    }
    if ($card.walkthrough_url -cne "/showcase/$($card.id)/") { throw "Unexpected walkthrough route: $($card.walkthrough_url)" }
    $sourcePath = Resolve-ShowcasePath $repoRoot $card.source_path
    $sourceText = [IO.File]::ReadAllText($sourcePath).Replace("`r`n", "`n")
    $downloadPath = Resolve-ShowcasePath (Join-Path $websiteRoot 'static') $card.source_url.TrimStart('/')
    if (-not (Test-Path -LiteralPath $downloadPath -PathType Leaf) -or
        [IO.File]::ReadAllText($downloadPath).Replace("`r`n", "`n") -cne $sourceText) {
        throw "Refresh the generating source download with Build-ShowcaseEvidence.ps1 -ExampleId $($card.id)."
    }
    foreach ($related in $card.walkthrough.related) {
        if ($related -cnotin @($catalog.cards.id)) { throw "Unknown related example '$related' on '$($card.id)'." }
    }
    $sources[$card.id] = $sourceText
    if ($card.powershell) {
        # The second language tab. Its document and picture come from Build-ShowcasePowerShell.ps1.
        $scriptPath = Resolve-ShowcasePath $repoRoot $card.powershell.source_path
        if ([IO.Path]::GetFileNameWithoutExtension($scriptPath) -cne $card.id) { throw "The PowerShell version of '$($card.id)' must be named after the card." }
        foreach ($url in $card.powershell.artifact_url, $card.powershell.image) {
            if (-not (Test-Path -LiteralPath (Resolve-ShowcasePath (Join-Path $websiteRoot 'static') $url.TrimStart('/')) -PathType Leaf)) {
                throw "Generate the PowerShell result with Build-ShowcasePowerShell.ps1 -ExampleId $($card.id)."
            }
        }
        $sources["$($card.id)--powershell"] = [IO.File]::ReadAllText($scriptPath).Replace("`r`n", "`n").TrimEnd() + "`n"
    }
    $extension = [IO.Path]::GetExtension($card.artifact_url).ToLowerInvariant()
    $preferred = switch ($extension) {
        '.xml' { if ($card.format_id -eq 'project') { 'inspect-project' } else { '' } }
        '.pdf' { 'inspect-pdf' }
        '.html' { 'html-to-pdf' }
        '.docx' { 'word-to-pdf' }
        '.xlsx' { 'excel-to-pdf' }
        '.pptx' { 'powerpoint-to-pdf' }
        '.md' { 'markdown-to-html' }
        default { '' }
    }
    $tools = @($browserCatalog.tools | Where-Object {
        $_.input.kind -in @('file', 'text') -and $extension -in $_.input.accept.Split(',')
    } | Sort-Object @{ Expression = {
        if ($_.id -eq $preferred) { 0 } elseif ($_.group -eq 'convert') { 1 } else { 2 }
    } }, id)
    if ($tools.Count -gt 0) {
        $browserLinks[$card.id] = @($tools | ForEach-Object {
            [ordered]@{ title = $_.title; url = "/browser/$($_.id)/"; artifact = $card.artifact_url }
        })
    }
    $title = $card.title | ConvertTo-Json -Compress
    $description = $card.description | ConvertTo-Json -Compress
    $languageLabel = ($catalog.source_languages | Where-Object id -CEQ $card.source_language).label
    if ($card.powershell) { $languageLabel = 'C# and PowerShell' }
    # The site check accepts titles of 30 to 60 characters and descriptions of 120 to 160.
    $named = $card.title.Contains($languageLabel, [StringComparison]::OrdinalIgnoreCase) ? $card.title : "$($card.title) in $languageLabel"
    $seoTitle = @("$named | OfficeIMO", $named, "$($card.title) | OfficeIMO") | Where-Object Length -LE 60 | Select-Object -First 1
    if (-not $seoTitle) { throw "Shorten the title of '$($card.id)': search results cut it after 60 characters." }
    if ($seoTitle.Length -lt 30) { throw "Lengthen the title of '$($card.id)': search results expect at least 30 characters." }
    $seoTitle = $seoTitle | ConvertTo-Json -Compress
    if ($card.description.Length -lt 120 -or $card.description.Length -gt 160) {
        throw "The description of '$($card.id)' has $($card.description.Length) characters. Use 120 to 160."
    }
    $expected[(Join-Path $pageRoot "$($card.id).md")] = @"
---
# Generated from data/showcase.json by scripts/Sync-ShowcaseWalkthroughs.ps1.
title: $title
description: $description
layout: showcase-example
meta.showcase_id: $($card.id)
meta.seo_title: $seoTitle
meta.data_shortcode: showcase-walkthrough
meta.data_path: showcase
meta.data_mode: override
---

Browse [the showcase](/showcase/) for generated documents and source code.
"@ + "`n"
}
# Code excerpts shown beside previews (product pages). A card's source marks the lines with `#region Excerpt:<card id>` and `#endregion`,
# so what the page shows is always cut from the file that produced the document next to it.
$excerpts = [ordered]@{}
foreach ($card in @($catalog.cards | Where-Object source_path)) {
    $sourcePath = Resolve-ShowcasePath $repoRoot $card.source_path
    $text = [IO.File]::ReadAllText($sourcePath).Replace("`r`n", "`n")
    $match = [regex]::Match($text, '(?ms)^[ \t]*#region Excerpt:' + [regex]::Escape($card.id) + '[ \t]*\n(?<body>.*?)^[ \t]*#endregion[^\n]*$')
    if (-not $match.Success) { continue }
    $lines = @($match.Groups['body'].Value.TrimEnd("`n").Split("`n"))
    $indent = ($lines | Where-Object { $_.Trim() } | ForEach-Object { $_.Length - $_.TrimStart().Length } | Measure-Object -Minimum).Minimum
    $excerpts[$card.id] = (($lines | ForEach-Object { if ($_.Length -ge $indent) { $_.Substring($indent) } else { $_.TrimStart() } }) -join "`n")
}
$expected[(Join-Path $websiteRoot 'data/showcase_excerpts.json')] = ($excerpts | ConvertTo-Json -Depth 3).Replace("`r`n", "`n") + "`n"
$expected[(Join-Path $websiteRoot 'data/showcase_sources.json')] = ($sources | ConvertTo-Json -Depth 4).Replace("`r`n", "`n") + "`n"
$expected[(Join-Path $websiteRoot 'data/showcase_browser_tools.json')] = ($browserLinks | ConvertTo-Json -Depth 5).Replace("`r`n", "`n") + "`n"
foreach ($file in Get-ChildItem -LiteralPath $pageRoot -Filter '*.md' -File -ErrorAction SilentlyContinue) {
    if (-not $expected.Contains($file.FullName)) { throw "Unmapped generated showcase page needs review: $($file.FullName)" }
}
foreach ($entry in $expected.GetEnumerator()) {
    $content = $entry.Value.Replace("`r`n", "`n")
    $current = if (Test-Path -LiteralPath $entry.Key -PathType Leaf) { [IO.File]::ReadAllText($entry.Key).Replace("`r`n", "`n") } else { $null }
    if ($current -ceq $content) { continue }
    if ($Check) { throw "Generated showcase content is stale: $($entry.Key). Run Sync-ShowcaseWalkthroughs.ps1." }
    New-Item -ItemType Directory -Path (Split-Path -Parent $entry.Key) -Force | Out-Null
    [IO.File]::WriteAllText($entry.Key, $content, [Text.UTF8Encoding]::new($false))
}
Write-Host "Showcase walkthroughs verified: $($cards.Count) pages with code from their generating files, $($excerpts.Count) product-page excerpts."
