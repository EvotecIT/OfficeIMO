param(
    [string] $SiteRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path
)

$ErrorActionPreference = 'Stop'
$SiteRoot = (Resolve-Path -LiteralPath $SiteRoot).Path
# Git ignores these files because earlier pipeline steps write them, so a plain checkout has to produce them first.
$producers = [ordered]@{
    'static/data/aot-compatibility.json' = '../Build/Test-AotProjectCoverage.ps1 -JsonOutputPath ./static/data/aot-compatibility.json'
    'content/docs/capabilities/packages/index.md' = './scripts/Build-CapabilityCatalog.ps1'
    'data/office_conversion_routes.json' = './scripts/Build-CapabilityCatalog.ps1'
    'data/api_links.json' = './scripts/Build-ApiCrossLinks.ps1'
}
$missing = @($producers.Keys | Where-Object { -not (Test-Path -LiteralPath (Join-Path $SiteRoot $_) -PathType Leaf) })
if ($missing.Count -gt 0) {
    throw "The website build generates $($missing -join ', '), and this checkout does not have $(if ($missing.Count -eq 1) { 'it' } else { 'them' }) yet. " +
        "In the Website folder run ./scripts/Build-DocumentationCatalog.ps1, then $(@($missing | ForEach-Object { $producers[$_] } | Select-Object -Unique) -join ', then '), and run this check again."
}
$null = & (Join-Path $PSScriptRoot 'Test-PSWriteOfficeCatalog.ps1') -SiteRoot $SiteRoot
. (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Checkout.ps1')
# The module is the configured PSWriteOffice source; when the reference is current, both have the same version.
$snapshot = Get-PSWriteOfficeSnapshotState -SiteRoot $SiteRoot
$failures = [System.Collections.Generic.List[string]]::new()

function Add-Failure([string] $Message) { $failures.Add($Message) }

$siteConfiguration = Get-Content -LiteralPath (Join-Path $SiteRoot 'site.json') -Raw | ConvertFrom-Json
$contentSecurityPolicy = [string] $siteConfiguration.AgentReadiness.SecurityHeaders.ContentSecurityPolicyValue
if ($contentSecurityPolicy -notmatch '(?:^|;)\s*img-src\s+[^;]*\bblob:') {
    Add-Failure 'The site Content Security Policy must allow blob: images so browser-local conversion previews can render.'
}

function Test-ResponsiveImageRule([string] $Path, [string] $Label) {
    $css = Get-Content -LiteralPath $Path -Raw
    if ($css -notmatch '(?s)(?:^|})\s*img\s*\{[^}]*\bheight\s*:\s*auto\s*;?[^}]*\}') {
        Add-Failure "$Label must preserve intrinsic image aspect ratios with an img { height: auto; } rule."
    }
}

function Get-PngDimensions([string] $Path) {
    [byte[]] $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -lt 24 -or
        $bytes[0] -ne 137 -or $bytes[1] -ne 80 -or
        $bytes[2] -ne 78 -or $bytes[3] -ne 71) {
        throw "'$Path' is not a PNG file with an IHDR chunk."
    }

    $width = ([int] $bytes[16] -shl 24) -bor
        ([int] $bytes[17] -shl 16) -bor
        ([int] $bytes[18] -shl 8) -bor
        [int] $bytes[19]
    $height = ([int] $bytes[20] -shl 24) -bor
        ([int] $bytes[21] -shl 16) -bor
        ([int] $bytes[22] -shl 8) -bor
        [int] $bytes[23]
    return [pscustomobject] @{ Width = $width; Height = $height }
}

$docsRoot = Join-Path $SiteRoot 'content\docs'
$tocPath = Join-Path $docsRoot 'toc.json'
$toc = Get-Content -LiteralPath $tocPath -Raw | ConvertFrom-Json
$criticalCssPath = Join-Path $SiteRoot 'themes\officeimo\critical.css'
$appCssPath = Join-Path $SiteRoot 'themes\officeimo\assets\app.css'
Test-ResponsiveImageRule -Path $criticalCssPath -Label 'Critical site CSS'
Test-ResponsiveImageRule -Path $appCssPath -Label 'Full site CSS'

$tocEntries = @($toc | ForEach-Object {
    if ($_.path) { $_ }
    @($_.items)
}) | Where-Object { $_.path }

foreach ($entry in $tocEntries) {
    $sourcePath = Join-Path $docsRoot ([string] $entry.path)
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) {
        Add-Failure "Navigation entry '$($entry.title)' points to missing source '$($entry.path)'."
    }
}

$docs = @(Get-ChildItem -LiteralPath $docsRoot -Recurse -File -Filter '*.md')
foreach ($doc in $docs) {
    $raw = Get-Content -LiteralPath $doc.FullName -Raw
    $relativePath = [System.IO.Path]::GetRelativePath($docsRoot, $doc.FullName)
    # Comment lines inside fenced code (YAML, TOML, shell) are not headings.
    $prose = [regex]::Replace($raw, '(?ms)^(```|~~~).*?^\1', '')
    if ($prose -match '(?m)^#\s+') {
        Add-Failure "'$relativePath' contains a body H1; the docs layout already renders the page title."
    }
    if ($raw -match '/examples/pswriteoffice/') {
        Add-Failure "'$relativePath' links to the retired /examples/pswriteoffice route."
    }
    if ($raw -match '(?i)Market Position|Out Of Scope Here|should position itself|What we do not have yet') {
        Add-Failure "'$relativePath' contains internal positioning or planning copy that does not belong in customer documentation."
    }
}

$navigationPaths = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
if (@($toc | Where-Object href -EQ '/docs/').Count -eq 1) {
    [void] $navigationPaths.Add('index.md')
}
foreach ($entry in $tocEntries) {
    [void] $navigationPaths.Add(([string] $entry.path).Replace('\', '/'))
}
foreach ($doc in $docs) {
    $relativePath = [System.IO.Path]::GetRelativePath($docsRoot, $doc.FullName).Replace('\', '/')
    if (-not $navigationPaths.Contains($relativePath)) {
        Add-Failure "'$relativePath' is missing from the documentation navigation."
    }
}

$publicContentFiles = @(
    Get-ChildItem -LiteralPath (Join-Path $SiteRoot 'content') -Recurse -File |
        Where-Object Extension -In '.md', '.html'
    Get-ChildItem -LiteralPath (Join-Path $SiteRoot 'data') -File |
        Where-Object Extension -EQ '.json'
)
foreach ($publicContentFile in $publicContentFiles) {
    $publicContent = Get-Content -LiteralPath $publicContentFile.FullName -Raw
    if ($publicContent -match 'github\.com/EvotecIT/OfficeIMO/(?:blob|tree)/main(?:/|")') {
        Add-Failure "'$([System.IO.Path]::GetRelativePath($SiteRoot, $publicContentFile.FullName))' uses the nonexistent OfficeIMO 'main' branch in a public link."
    }
    if ($publicContent -match 'https://(?:github\.com/EvotecIT/PSWriteOffice/(?:tree|blob)/|raw\.githubusercontent\.com/EvotecIT/PSWriteOffice/)(?:main|master)(?=[/?#\s"''<>)]|$)') {
        Add-Failure "'$([IO.Path]::GetRelativePath($SiteRoot, $publicContentFile.FullName))' contains a floating PSWriteOffice repository reference."
    }
}

$powerPointImageExportPath = Join-Path $docsRoot 'powerpoint\image-export\index.md'
$powerPointImageExport = Get-Content -LiteralPath $powerPointImageExportPath -Raw
if ($powerPointImageExport -notmatch 'PowerPointDocument\.Load\("Quarterly-Review\.pptx"\)') {
    Add-Failure 'The PowerPoint image-export guide must load existing presentations through PowerPointDocument.Load.'
}

$showcasePath = Join-Path $SiteRoot 'data\showcase.json'
$showcase = Get-Content -LiteralPath $showcasePath -Raw | ConvertFrom-Json
if (@($showcase.cards).Count -lt 11) {
    Add-Failure 'The showcase must retain at least eleven evidence-backed workflows.'
}
foreach ($requiredFormat in 'Word', 'RTF', 'Markdown', 'OpenDocument') {
    if (@($showcase.cards | Where-Object format -eq $requiredFormat).Count -lt 1) {
        Add-Failure "The showcase must expose at least one evidence-backed $requiredFormat workflow."
    }
}
$duplicateEvidenceLabels = @(
    $showcase.cards |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string] $_.evidence_label) } |
        Group-Object { ([string] $_.evidence_label).Trim().ToUpperInvariant() } |
        Where-Object Count -gt 1
)
foreach ($duplicateLabel in $duplicateEvidenceLabels) {
    Add-Failure "Showcase evidence link label '$($duplicateLabel.Group[0].evidence_label)' must identify one destination."
}
foreach ($card in @($showcase.cards)) {
    foreach ($requiredProperty in @(
        'format', 'title', 'description', 'preview_kind', 'proof', 'limit',
        'artifact_url', 'artifact_label',
        'source_url', 'guide_url', 'api_url'
    )) {
        if ([string]::IsNullOrWhiteSpace([string] $card.$requiredProperty)) {
            Add-Failure "Showcase card '$($card.title)' is missing '$requiredProperty'."
        }
    }

    if (@($card.downloads).Count -eq 0) {
        Add-Failure "Showcase card '$($card.title)' has no downloads."
    }
    foreach ($download in @($card.downloads)) {
        if ([string]::IsNullOrWhiteSpace([string] $download.label)) {
            Add-Failure "Showcase card '$($card.title)' has an unlabeled download."
        }
    }
    $localUrls = @($card.downloads.url) + @($card.artifact_url, $card.source_url)
    if ($card.evidence_url) { $localUrls += $card.evidence_url }
    foreach ($localUrl in $localUrls) {
        if (-not $localUrl.StartsWith('/downloads/showcase/', [StringComparison]::Ordinal)) {
            Add-Failure "Showcase card '$($card.title)' uses a non-evidence URL: $localUrl"
            continue
        }

        $localPath = Join-Path (Join-Path $SiteRoot 'static') $localUrl.TrimStart([char[]] '/')
        if (-not (Test-Path -LiteralPath $localPath -PathType Leaf)) {
            Add-Failure "Showcase card '$($card.title)' points to missing evidence '$localUrl'."
        }
    }

    if ($card.preview_kind -eq 'image') {
        if ([string]::IsNullOrWhiteSpace([string] $card.image) -or
            [string] $card.image -match '/images/formats/') {
            Add-Failure "Showcase card '$($card.title)' must use generated visual evidence, not a format icon."
        } else {
            $previewPath = Join-Path (Join-Path $SiteRoot 'static') ([string] $card.image).TrimStart([char[]] '/')
            if (-not (Test-Path -LiteralPath $previewPath -PathType Leaf)) {
                Add-Failure "Showcase card '$($card.title)' points to missing preview '$($card.image)'."
            } elseif ([System.IO.Path]::GetExtension($previewPath) -ieq '.png') {
                $dimensions = Get-PngDimensions $previewPath
                if ($dimensions.Width -ne [int] $card.image_width -or
                    $dimensions.Height -ne [int] $card.image_height) {
                    Add-Failure "Showcase card '$($card.title)' declares $($card.image_width)x$($card.image_height), but its PNG is $($dimensions.Width)x$($dimensions.Height)."
                }
            }
        }
    } elseif ($card.preview_kind -eq 'reader') {
        if (@($card.preview_items).Count -lt 3 -or [string]::IsNullOrWhiteSpace([string] $card.preview_title)) {
            Add-Failure "Showcase card '$($card.title)' has an incomplete Reader preview."
        }
    } elseif ($card.preview_kind -eq 'onenote') {
        foreach ($previewProperty in 'preview_title', 'preview_heading', 'preview_body', 'preview_item') {
            if ([string]::IsNullOrWhiteSpace([string] $card.$previewProperty)) {
                Add-Failure "Showcase card '$($card.title)' is missing OneNote preview field '$previewProperty'."
            }
        }
    } else {
        Add-Failure "Showcase card '$($card.title)' has unsupported preview kind '$($card.preview_kind)'."
    }
}

$showcaseManifestPath = Join-Path $SiteRoot 'static\downloads\showcase\manifest.json'
$showcaseManifest = Get-Content -LiteralPath $showcaseManifestPath -Raw | ConvertFrom-Json
if ($showcaseManifest.schema -ne 'officeimo.showcase-evidence' -or $showcaseManifest.schemaVersion -ne 1) {
    Add-Failure 'The showcase evidence manifest has an unsupported schema.'
}
$manifestPaths = @($showcaseManifest.artifacts | ForEach-Object { [string] $_.path })
. (Join-Path $PSScriptRoot 'ShowcaseEvidence.Helpers.ps1')
. (Join-Path $PSScriptRoot 'ShowcaseEvidence.Provenance.ps1')
$showcaseModuleVersion = [string] $snapshot.Module.ModuleVersion
$generationEvidence = @(Complete-ShowcaseGenerationEvidence -RepositoryRoot (Split-Path -Parent $SiteRoot) -Catalog $showcase -Artifacts @($showcaseManifest.artifacts) -Previous @($showcaseManifest.generations) -Generated @{} -ModuleVersion $showcaseModuleVersion)
foreach ($generation in $generationEvidence) {
    if ($generation.state -cne 'generated' -or $generation.previewReview.state -cne 'reviewed') {
        Add-Failure "PowerShell showcase '$($generation.exampleId)' needs matching generation evidence and completed preview review."
    }
}
foreach ($artifact in @($showcaseManifest.artifacts)) {
    $artifactPath = Join-Path (Join-Path $SiteRoot 'static') ([string] $artifact.path).TrimStart([char[]] '/')
    if (-not (Test-Path -LiteralPath $artifactPath -PathType Leaf)) {
        Add-Failure "Showcase manifest artifact '$($artifact.id)' is missing '$($artifact.path)'."
        continue
    }

    $file = Get-Item -LiteralPath $artifactPath
    if ($file.Length -ne [long] $artifact.bytes) {
        Add-Failure "Showcase manifest artifact '$($artifact.id)' has a stale byte count."
    }
    $actualHash = (Get-FileHash -LiteralPath $artifactPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actualHash -ne [string] $artifact.sha256) {
        Add-Failure "Showcase manifest artifact '$($artifact.id)' has a stale SHA-256 hash."
    }
}
foreach ($card in @($showcase.cards)) {
    $cardEvidence = @($card.downloads.url) + @([string] $card.artifact_url, [string] $card.source_url)
    if ($card.evidence_url) { $cardEvidence += [string] $card.evidence_url }
    if ($card.preview_kind -eq 'image') {
        $cardEvidence += [string] $card.image
    }
    foreach ($evidenceUrl in $cardEvidence) {
        if ($manifestPaths -notcontains $evidenceUrl) {
            Add-Failure "Showcase card '$($card.title)' evidence '$evidenceUrl' is missing from the manifest."
        }
    }
}

$footerData = Get-Content -LiteralPath (Join-Path $SiteRoot 'data\footer.json') -Raw | ConvertFrom-Json
if ($footerData.brand.companyName -ne 'Evotec Services sp. z o.o.' -or
    $footerData.brand.companyLink -ne 'https://evotec.xyz') {
    Add-Failure 'The shared footer data must link Evotec Services sp. z o.o. to https://evotec.xyz.'
}
$sharedFooterMarkup = Get-Content -LiteralPath (Join-Path $SiteRoot 'themes\officeimo\partials\footer.html') -Raw
if ($sharedFooterMarkup -notmatch 'Developed by\s+<a' -or
    $sharedFooterMarkup -notmatch 'data\.footer\.brand\.companyLink' -or
    $sharedFooterMarkup -notmatch 'data\.footer\.brand\.companyName') {
    Add-Failure 'footer.html must render the company name and link from shared footer data.'
}
$apiFooterMarkup = Get-Content -LiteralPath (Join-Path $SiteRoot 'themes\officeimo\partials\api-footer.html') -Raw
if ($apiFooterMarkup -notmatch 'href="https://evotec\.xyz"[^>]*>Evotec Services sp\. z o\.o\.</a>') {
    Add-Failure 'api-footer.html must render Evotec Services sp. z o.o. as the evotec.xyz link.'
}

$readerCard = @($showcase.cards | Where-Object preview_kind -eq 'reader') | Select-Object -First 1
$readerEvidencePath = Join-Path (Join-Path $SiteRoot 'static') ([string] $readerCard.artifact_url).TrimStart([char[]] '/')
$readerEvidenceRaw = Get-Content -LiteralPath $readerEvidencePath -Raw
$readerEvidence = $readerEvidenceRaw | ConvertFrom-Json
if ($readerEvidence.schemaId -ne 'officeimo.document.read-result' -or
    $readerEvidence.schemaVersion -ne 7 -or
    $readerEvidence.kind -ne 'PowerPoint' -or
    @($readerEvidence.chunks).Count -ne 4) {
    Add-Failure 'The bundled Reader proof is not the expected four-slide schema-v7 PowerPoint result.'
}
if ($readerEvidenceRaw -match '"path"\s*:\s*"[A-Za-z]:\\\\') {
    Add-Failure 'The bundled Reader proof leaks a machine-local repository path.'
}
foreach ($previewItem in @($readerCard.preview_items)) {
    if ([string] $readerEvidence.markdown -notmatch [regex]::Escape([string] $previewItem)) {
        Add-Failure "Reader preview item '$previewItem' is not present in the bundled Reader output."
    }
}

$oneNoteCard = @($showcase.cards | Where-Object preview_kind -eq 'onenote') | Select-Object -First 1
$oneNoteHtmlPath = Join-Path $SiteRoot 'static\downloads\showcase\onenote\offline-planning.html.txt'
$oneNoteHtml = Get-Content -LiteralPath $oneNoteHtmlPath -Raw
$oneNoteText = $oneNoteHtml -replace '<[^>]+>', ''
foreach ($previewProperty in 'preview_title', 'preview_heading', 'preview_body', 'preview_item') {
    if ($oneNoteText -notmatch [regex]::Escape([string] $oneNoteCard.$previewProperty)) {
        Add-Failure "OneNote preview field '$previewProperty' is not present in the bundled HTML export."
    }
}

$downloadsCatalogPath = Join-Path $SiteRoot 'data\downloads_catalog.json'
$downloadsCatalog = Get-Content -LiteralPath $downloadsCatalogPath -Raw | ConvertFrom-Json
$downloadPackages = @($downloadsCatalog.sections.packages)
$rtfDownload = @($downloadPackages | Where-Object registry_package -eq 'OfficeIMO.Rtf') | Select-Object -First 1
if ($null -eq $rtfDownload -or
    $rtfDownload.product_url -ne '/products/rtf/' -or
    $rtfDownload.docs_url -ne '/docs/rtf/') {
    Add-Failure 'The Downloads catalog must expose OfficeIMO.Rtf with its dedicated product and documentation routes.'
}
$epubDownload = @($downloadPackages | Where-Object registry_package -eq 'OfficeIMO.Epub') | Select-Object -First 1
if ($null -eq $epubDownload -or
    $epubDownload.product_url -ne '/products/epub/' -or
    $epubDownload.docs_url -ne '/docs/epub/') {
    Add-Failure 'The Downloads catalog must route OfficeIMO.Epub to its dedicated product and documentation pages.'
}

$openTextFormatsPath = Join-Path $docsRoot 'pswriteoffice\open-text-formats\index.md'
$openTextFormats = Get-Content -LiteralPath $openTextFormatsPath -Raw
if ($openTextFormats -notmatch '(?m)^\s*-\s+/docs/pswriteoffice/markdown/\s*$') {
    Add-Failure 'The retired PSWriteOffice Markdown URL is not preserved as an alias of the open and text formats guide.'
}

$conversionRoutesTemplatePath = Join-Path $SiteRoot 'themes\officeimo\partials\shortcodes\conversion-routes.html'
$conversionRoutesTemplate = Get-Content -LiteralPath $conversionRoutesTemplatePath -Raw
if ($conversionRoutesTemplate -notmatch 'data\.office_conversion_routes' -or
    $conversionRoutesTemplate -notmatch 'for\s+route\s+in\s+catalog\.routes') {
    Add-Failure 'The conversion route shortcode must use the shared catalog through Scriban syntax.'
}
if ($conversionRoutesTemplate -match 'site\.Data|\$catalog\s*:=|(?m)^\s{4,}<tr\s+data-conversion-route') {
    Add-Failure 'The conversion route shortcode contains renderer-incompatible or Markdown-code-block syntax.'
}

$catalogPath = Join-Path $SiteRoot 'data\documentation_catalog.json'
$catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json
if ($catalog.repository.productionComponentCount -ne @($catalog.components).Count) {
    Add-Failure 'The OfficeIMO component summary does not match the generated component list.'
}
$categoryComponentIndexes = @($catalog.categories | ForEach-Object { @($_.componentIndexes) })
if ($categoryComponentIndexes.Count -ne @($catalog.components).Count -or
    @($categoryComponentIndexes | Sort-Object -Unique).Count -ne @($catalog.components).Count) {
    Add-Failure 'Documentation catalog category indexes must cover every component exactly once.'
}
foreach ($category in @($catalog.categories)) {
    $indexes = @($category.componentIndexes)
    if ($indexes.Count -ne [int] $category.componentCount) {
        Add-Failure "Documentation category '$($category.name)' index count does not match its component count."
        continue
    }
    foreach ($index in $indexes) {
        if ([int] $index -lt 0 -or [int] $index -ge @($catalog.components).Count -or
            [string] $catalog.components[[int] $index].category -ne [string] $category.name) {
            Add-Failure "Documentation category '$($category.name)' contains an invalid component index '$index'."
        }
    }
}
if ([int] $catalog.repository.conceptualPageCount -ne $docs.Count) {
    Add-Failure "The generated conceptual page count is $($catalog.repository.conceptualPageCount); expected $($docs.Count) from the current documentation source."
}
$repositoryRoot = Split-Path -Parent (Resolve-Path -LiteralPath $SiteRoot).Path
$inventory = & (Join-Path $PSScriptRoot 'Get-DocumentationProjectInventory.ps1') -RepositoryRoot $repositoryRoot
$expectedRepositoryCounts = [ordered]@{
    projectCount = @($inventory.All).Count
    productionComponentCount = @($inventory.Production).Count
    testProjectCount = @($inventory.Tests).Count
    benchmarkProjectCount = @($inventory.Benchmarks).Count
    validationProjectCount = @($inventory.Validation).Count
}
foreach ($expectedCount in $expectedRepositoryCounts.GetEnumerator()) {
    $actual = [int] $catalog.repository.($expectedCount.Key)
    if ($actual -ne $expectedCount.Value) {
        Add-Failure "The OfficeIMO $($expectedCount.Key) is $actual; expected $($expectedCount.Value) from the current repository inventory."
    }
}
if (@(Compare-Object @($catalog.components.name | Sort-Object) @($inventory.Production.BaseName | Sort-Object)).Count -gt 0) {
    Add-Failure 'The documentation catalog does not cover the current production project inventory.'
}
foreach ($project in @($inventory.Production)) {
    $component = @($catalog.components | Where-Object name -eq $project.BaseName)
    if ($component.Count -ne 1) { continue }
    $sourceCount = @(Get-ChildItem -LiteralPath $project.DirectoryName -Recurse -File -Filter '*.cs' |
        Where-Object {
            $relative = [IO.Path]::GetRelativePath($project.DirectoryName, $_.FullName).Replace('\', '/')
            $relative -notmatch '(^|/)(?:bin|obj)(?:/|$)'
        }).Count
    if ([int] $component[0].sourceFileCount -ne $sourceCount) {
        Add-Failure "The generated $($project.BaseName) source count is $($component[0].sourceFileCount); expected $sourceCount from the current source tree."
    }
}
if (@($catalog.components | Where-Object { [string]::IsNullOrWhiteSpace($_.description) }).Count -gt 0) {
    Add-Failure 'One or more OfficeIMO catalog components have no description.'
}
$rtfCatalogComponents = @($catalog.components | Where-Object name -Like 'OfficeIMO.Rtf*')
if ($rtfCatalogComponents.Count -eq 0 -or
    @($rtfCatalogComponents | Where-Object docsUrl -ne '/docs/rtf/').Count -gt 0) {
    Add-Failure 'Every generated OfficeIMO.Rtf catalog entry must route to the dedicated RTF guide.'
}
$epubCatalogComponents = @($catalog.components | Where-Object name -Like 'OfficeIMO.Epub*')
if ($epubCatalogComponents.Count -eq 0 -or
    @($epubCatalogComponents | Where-Object docsUrl -ne '/docs/epub/').Count -gt 0) {
    Add-Failure 'Every generated OfficeIMO.Epub catalog entry must route to the dedicated EPUB guide.'
}

$expectedIntegrationGuides = [ordered]@{
    'OfficeIMO.Html.Rtf' = '/docs/html/'
    'OfficeIMO.Mhtml' = '/docs/html/'
    'OfficeIMO.Email.Pdf' = '/docs/email/'
    'OfficeIMO.Mhtml.Pdf' = '/docs/html/'
}
foreach ($expectedGuide in $expectedIntegrationGuides.GetEnumerator()) {
    $component = @($catalog.components | Where-Object name -eq $expectedGuide.Key)
    if ($component.Count -ne 1 -or $component[0].docsUrl -ne $expectedGuide.Value) {
        Add-Failure "$($expectedGuide.Key) must route to '$($expectedGuide.Value)' in the documentation catalog."
    }
}

$pipelinePath = Join-Path $SiteRoot 'pipeline.json'
$pipeline = Get-Content -LiteralPath $pipelinePath -Raw | ConvertFrom-Json
$apiAssemblies = @($pipeline.steps | Where-Object task -eq 'apidocs' | ForEach-Object {
    foreach ($source in $(if ($_.inputs) { $_.inputs } else { $_ })) {
        [System.IO.Path]::GetFileNameWithoutExtension([string] $source.assembly)
    }
} | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
$expectedApiReferenceCount = $apiAssemblies.Count
if (Test-Path -LiteralPath (Join-Path $SiteRoot 'data/apidocs/powershell/command-metadata.json') -PathType Leaf) {
    $expectedApiReferenceCount++
}
if ([int] $catalog.repository.apiReferenceCount -ne $expectedApiReferenceCount) {
    Add-Failure 'The generated API reference total does not match the configured API sources.'
}
$psWriteOfficeModule = Import-PowerShellDataFile -LiteralPath (Join-Path $SiteRoot 'data/apidocs/powershell/PSWriteOffice.psd1')
$psWriteOfficeVersion = [string] $psWriteOfficeModule.ModuleVersion
$apiEvidence = Get-Content -LiteralPath (Join-Path $SiteRoot 'data/apidocs/powershell/bundle-manifest.json') -Raw | ConvertFrom-Json
$psWriteOfficeSource = @([pscustomobject]@{ Ref = $apiEvidence.sourceCommit })
$moduleSource = Join-Path (Split-Path -Parent $SiteRoot) 'PowerShell/PSWriteOffice'
if (-not (Test-Path -LiteralPath (Join-Path $moduleSource 'PSWriteOffice.psd1')) -or
    $psWriteOfficeVersion -notmatch '^\d+\.\d+\.\d+$' -or
    $apiEvidence.sourceCommit -cnotmatch '^[0-9a-f]{40}$') {
    Add-Failure 'The PowerShell API must identify its OfficeIMO source revision and public module version.'
}
$expectedApiDocsHomes = [ordered]@{
    'build-apidocs-html-rtf' = '/docs/html/'
    'build-apidocs-mhtml' = '/docs/html/'
    'build-apidocs-email-pdf' = '/docs/email/'
    'build-apidocs-mhtml-pdf' = '/docs/html/'
    'build-apidocs-ocr' = '/docs/capabilities/packages/'
    'build-apidocs-ocr-process' = '/docs/capabilities/packages/'
    'build-apidocs-ocr-tesseract' = '/docs/capabilities/packages/'
    'build-apidocs-reader-ocr' = '/docs/reader/'
    'build-apidocs-pdf-ocr' = '/docs/pdf/'
}
foreach ($expectedHome in $expectedApiDocsHomes.GetEnumerator()) {
    $apiDocsStep = @($pipeline.steps | Where-Object id -eq $expectedHome.Key)
    if ($apiDocsStep.Count -ne 1 -or $apiDocsStep[0].docsHome -ne $expectedHome.Value) {
        Add-Failure "$($expectedHome.Key) must link generated API pages to '$($expectedHome.Value)'."
    }
}

$converterPublishStep = @($pipeline.steps | Where-Object id -eq 'publish-browser-converter')
if ($converterPublishStep.Count -ne 1 -or $converterPublishStep[0].clean -ne $true) {
    Add-Failure 'The browser converter publish step must clean its output so stale fingerprinted WebAssembly assets cannot be deployed or counted by the size gate.'
}

$aotMatrixPath = Join-Path $SiteRoot 'static\data\aot-compatibility.json'
$aotMatrix = Get-Content -LiteralPath $aotMatrixPath -Raw | ConvertFrom-Json
if ($aotMatrix.summary.productionProjectCount -ne $catalog.repository.productionComponentCount) {
    Add-Failure 'The NativeAOT matrix does not account for every production project.'
}
$expectedAotClassifications = [ordered]@{
    fullyRootedLibraryCount = 'native-full-surface'
    boundedWorkflowLibraryCount = 'native-bounded-workflow'
    nativeExecutableCount = 'native-executable'
    nativeLibraryCount = 'native-library'
    nativeWindowsDriverCount = 'native-windows-driver'
    nativeBuildAnalyzerCount = 'native-build-analyzer'
    managedCrossPlatformProjectCount = 'managed-cross-platform'
    managedWindowsProjectCount = 'managed-windows'
    iosHostUnqualifiedProjectCount = 'ios-host-unqualified'
}
foreach ($classification in $expectedAotClassifications.GetEnumerator()) {
    $expected = @($aotMatrix.components | Where-Object classification -eq $classification.Value).Count
    if ([int] $aotMatrix.summary.($classification.Key) -ne $expected) {
        Add-Failure "The NativeAOT $($classification.Key) summary does not match its classified components."
    }
}
if ([int] $aotMatrix.summary.nativeAotValidatedProjectCount -ne @($aotMatrix.components | Where-Object nativeAotValidated -eq $true).Count) {
    Add-Failure 'The NativeAOT validation total does not match its component evidence.'
}
if (@(Compare-Object @($catalog.components.name | Sort-Object) @($aotMatrix.components.name | Sort-Object)).Count -gt 0) {
    Add-Failure 'The NativeAOT matrix and documentation catalog cover different production components.'
}
if (@($aotMatrix.components).Count -ne $catalog.repository.productionComponentCount) {
    Add-Failure 'The NativeAOT component list is incomplete.'
}

$powerShellCatalogPath = Join-Path $SiteRoot 'data\pswriteoffice_command_catalog.json'
$powerShellCatalog = Get-Content -LiteralPath $powerShellCatalogPath -Raw | ConvertFrom-Json
if ($powerShellCatalog.module.version -cne $psWriteOfficeVersion) {
    Add-Failure 'The PSWriteOffice catalog version must match the imported module manifest.'
}
$examplesPrefix = "https://github.com/EvotecIT/OfficeIMO/tree/master/PowerShell/PSWriteOffice/Examples"
foreach ($family in @($powerShellCatalog.families)) {
    $examplesUrl = [string] $family.examplesUrl
    if ($examplesUrl -cne $examplesPrefix -and
        -not $examplesUrl.StartsWith($examplesPrefix + '/', [StringComparison]::Ordinal)) {
        Add-Failure "PowerShell family '$($family.id)' must link to the examples on the master branch."
        continue
    }
}
if ($powerShellCatalog.module.commandCount -le 0) {
    Add-Failure 'The PSWriteOffice snapshot must contain at least one exported command.'
}
if ((@($powerShellCatalog.families | Measure-Object commandCount -Sum).Sum) -ne $powerShellCatalog.module.commandCount) {
    Add-Failure 'The PSWriteOffice family totals do not cover each command exactly once.'
}
if ($powerShellCatalog.module.aliasCount -lt 0) {
    Add-Failure 'The PSWriteOffice snapshot alias count cannot be negative.'
}

$apiSnapshotRoot = Join-Path $SiteRoot 'data/apidocs/powershell'
$apiBundle = Get-Content -LiteralPath (Join-Path $apiSnapshotRoot 'bundle-manifest.json') -Raw | ConvertFrom-Json
if ($apiBundle.schemaVersion -ne 1 -or $apiBundle.moduleName -cne 'PSWriteOffice' -or
    $apiBundle.moduleVersion -cne $psWriteOfficeVersion -or
    $apiBundle.sourceCommit -cne $psWriteOfficeSource[0].Ref) {
    Add-Failure 'The PowerShell API bundle provenance must identify the imported release.'
}
$apiSnapshotFileNames = @(Get-ChildItem -LiteralPath $apiSnapshotRoot -File | ForEach-Object Name)
foreach ($component in @(
    @{ Key = 'manifest'; File = 'PSWriteOffice.psd1' },
    @{ Key = 'help'; File = 'PSWriteOffice-Help.xml' },
    @{ Key = 'metadata'; File = 'command-metadata.json' }
)) {
    $path = Join-Path $apiSnapshotRoot $component.File
    $file = Get-Item -LiteralPath $path
    if ($apiSnapshotFileNames -cnotcontains $component.File) {
        Add-Failure "The PowerShell API $($component.Key) filename must use the canonical casing '$($component.File)'."
    }
    $evidence = $apiBundle.components.($component.Key)
    if ($null -eq $evidence -or $file.Length -ne $evidence.bytes -or
        (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ine $evidence.sha256) {
        Add-Failure "The PowerShell API $($component.Key) must match its release fingerprint."
    }
}

$codeExamplesPath = Join-Path $SiteRoot 'data\code_examples.json'
$codeExamples = Get-Content -LiteralPath $codeExamplesPath -Raw | ConvertFrom-Json
$powerShellExample = @($codeExamples.tabs | Where-Object language -EQ 'powershell')
if ($powerShellExample.Count -ne 1) {
    Add-Failure 'The home page must contain exactly one PowerShell example tab.'
} else {
    $tokens = $null
    $parseErrors = $null
    $exampleAst = [System.Management.Automation.Language.Parser]::ParseInput(
        [string] $powerShellExample[0].code,
        [ref] $tokens,
        [ref] $parseErrors)
    foreach ($parseError in @($parseErrors)) {
        Add-Failure "The home PowerShell example does not parse: $($parseError.Message)"
    }

    $commandMetadataPath = Join-Path $SiteRoot 'data\apidocs\powershell\command-metadata.json'
    $commandMetadata = Get-Content -LiteralPath $commandMetadataPath -Raw | ConvertFrom-Json
    $sourcePrefix = "https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/"
    foreach ($command in @($commandMetadata.commands | Where-Object sourcePath)) {
        $relativeSourcePath = (($command.sourcePath -replace '\\', '/') -split '/' |
            ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
        $expectedSourceUrl = $sourcePrefix + $relativeSourcePath
        if ([int] $command.sourceLine -gt 0) { $expectedSourceUrl += "#L$($command.sourceLine)" }
        if ($command.sourceUrl -cne $expectedSourceUrl) {
            Add-Failure "PowerShell command '$($command.name)' must link to its source path and line on the master branch."
        }
    }
    $commandByName = @{}
    foreach ($command in @($commandMetadata.commands)) {
        $commandByName[[string] $command.name] = [string] $command.name
        foreach ($alias in @($command.aliases)) {
            $commandByName[[string] $alias] = [string] $command.name
        }
    }

    $apiLinks = Get-Content -LiteralPath (Join-Path $SiteRoot 'data/api_links.json') -Raw | ConvertFrom-Json
    $patchReportLinks = @($apiLinks.pages.'/showcase/pswriteoffice-patch-report/')
    if (@($patchReportLinks | Where-Object { $_.n -ceq 'Convert-OfficeDocument' -and $_.h -ceq '/api/powershell/convert-officedocument/' }).Count -ne 1) {
        Add-Failure 'The PowerShell patch-report walkthrough must link its PDF export step to the canonical command reference.'
    }
    foreach ($page in $apiLinks.pages.PSObject.Properties | Where-Object Name -Like '/docs/pswriteoffice/*') {
        foreach ($link in $page.Value) {
            if ($link.h -like '/api/powershell/*' -and -not $commandByName.ContainsKey($link.n)) {
                Add-Failure "PowerShell API link '$($link.n)' on '$($page.Name)' is absent from the current command catalog."
            } elseif ($commandByName.ContainsKey($link.n) -and $link.h -cne "/api/powershell/$($commandByName[$link.n].ToLowerInvariant())/") {
                Add-Failure "PowerShell command or alias '$($link.n)' must link to its canonical command on '$($page.Name)'."
            }
        }
    }
    foreach ($manifest in Get-ChildItem -LiteralPath (Join-Path $SiteRoot 'data/apidocs/related') -Filter '*.json') {
        foreach ($entry in @(Get-Content -LiteralPath $manifest.FullName -Raw | ConvertFrom-Json)) {
            if ($manifest.Name -eq 'powershell.json') {
                foreach ($target in @($entry.targets)) {
                    if (-not $commandByName.ContainsKey($target) -or $commandByName[$target] -cne $target) {
                        Add-Failure "Related PowerShell target '$target' on '$($entry.url)' must name a current canonical command."
                    }
                }
            }
            if (@($entry.targets).Count -ne @($entry.targets | Sort-Object -Unique).Count) {
                Add-Failure "Related content '$($entry.url)' has duplicate canonical targets in '$($manifest.Name)'."
            }
        }
    }

    [xml] $help = Get-Content -LiteralPath (Join-Path $SiteRoot 'data\apidocs\powershell\PSWriteOffice-Help.xml') -Raw
    $helpNamespaces = [System.Xml.XmlNamespaceManager]::new($help.NameTable)
    $helpNamespaces.AddNamespace('command', 'http://schemas.microsoft.com/maml/dev/command/2004/10')
    $helpNamespaces.AddNamespace('maml', 'http://schemas.microsoft.com/maml/2004/10')

    # Between releases the example may use commands and parameters that the committed help does not have yet.
    if (-not $snapshot.IsCurrent) {
        $checkoutHelp = Get-PSWriteOfficeCheckoutHelp -ModuleRoot $snapshot.ModuleRoot -Commands $snapshot.Commands
        $commandByName = @{}
        foreach ($name in $checkoutHelp.Keys) {
            $commandByName[$name] = $name
            foreach ($alias in $checkoutHelp[$name].Aliases) { $commandByName[$alias] = $name }
        }
    }
    $commandAsts = @($exampleAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] }, $true))
    foreach ($commandAst in $commandAsts) {
        $invokedName = $commandAst.GetCommandName()
        if ([string]::IsNullOrWhiteSpace($invokedName) -or -not $commandByName.ContainsKey($invokedName)) {
            Add-Failure "The home PowerShell example uses unknown PSWriteOffice command or alias '$invokedName'."
            continue
        }

        $canonicalName = $commandByName[$invokedName]
        if (-not $snapshot.IsCurrent) {
            foreach ($parameterAst in @($commandAst.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] })) {
                if (-not $checkoutHelp[$canonicalName].Parameters.Contains($parameterAst.ParameterName)) {
                    Add-Failure "The home PowerShell example uses unknown parameter '-$($parameterAst.ParameterName)' on '$invokedName'."
                }
            }
            continue
        }
        $helpCommand = $help.SelectSingleNode("//command:command[command:details/command:name='$canonicalName']", $helpNamespaces)
        if ($null -eq $helpCommand) {
            Add-Failure "The home PowerShell example command '$invokedName' has no generated help entry for '$canonicalName'."
            continue
        }

        $parameterMap = @{}
        foreach ($parameterNode in @($helpCommand.SelectNodes('command:syntax/command:syntaxItem/command:parameter', $helpNamespaces))) {
            $parameterName = [string] $parameterNode.SelectSingleNode('maml:name', $helpNamespaces).InnerText
            $parameterMap[$parameterName] = $parameterName
            foreach ($alias in @(([string] $parameterNode.aliases) -split '[,\s]+' | Where-Object { $_ -and $_ -ne 'none' })) {
                $parameterMap[$alias] = $parameterName
            }
        }

        $usedParameters = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($parameterAst in @($commandAst.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] })) {
            if (-not $parameterMap.ContainsKey($parameterAst.ParameterName)) {
                Add-Failure "The home PowerShell example uses unknown parameter '-$($parameterAst.ParameterName)' on '$invokedName'."
                continue
            }
            [void] $usedParameters.Add([string] $parameterMap[$parameterAst.ParameterName])
        }

        $syntaxItems = @($helpCommand.SelectNodes('command:syntax/command:syntaxItem', $helpNamespaces))
        $satisfiedSet = $false
        foreach ($syntaxItem in $syntaxItems) {
            $requiredNames = @($syntaxItem.SelectNodes("command:parameter[@required='true']/maml:name", $helpNamespaces) | ForEach-Object InnerText)
            if (@($requiredNames | Where-Object { -not $usedParameters.Contains($_) }).Count -eq 0) {
                $satisfiedSet = $true
                break
            }
        }
        if (-not $satisfiedSet) {
            Add-Failure "The home PowerShell example does not satisfy a mandatory parameter set for '$invokedName'."
        }
    }
}

$codeExamplesPartial = Get-Content -LiteralPath (Join-Path $SiteRoot 'themes\officeimo\partials\sections\code-examples.html') -Raw
if (-not $codeExamplesPartial.Contains('{{ tab.code | html.escape }}', [StringComparison]::Ordinal)) {
    Add-Failure 'Home code examples must HTML-escape generic type arguments and other source text.'
}

if ($failures.Count -gt 0) {
    # The pipeline includes the first stderr line in its failure summary.
    [Console]::Error.WriteLine("Documentation contract: $($failures -join '; ')")
    throw "Documentation contract validation failed:`n - $($failures -join "`n - ")"
}

[PSCustomObject]@{
    DocumentationPageCount = $docs.Count
    NavigationEntryCount = $tocEntries.Count
    ProductionComponentCount = $catalog.repository.productionComponentCount
    PowerShellCommandCount = $powerShellCatalog.module.commandCount
    Status = 'passed'
}
