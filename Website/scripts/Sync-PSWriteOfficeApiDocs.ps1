<#
.SYNOPSIS
Builds the PowerShell part of the website from the module in this checkout.
.DESCRIPTION
Writes the command help and metadata, the command catalog, the guide pages and their navigation. Git ignores all of
them except the navigation in content/docs/toc.json. The website build runs this script first. When the module, the
libraries and the build scripts are unchanged since the last run, the existing output is checked and kept.
.PARAMETER GuidesOnly
Writes the guide pages, navigation and command catalog from the module sources in seconds, without building the module.
The command reference under /api/powershell/ needs a full run.
#>
param(
    [string] $SiteRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path,
    [string] $PSWriteOfficeRoot = $env:PSWRITEOFFICE_ROOT,
    [string] $ExportedArtifactsRoot,
    [switch] $SkipDocumentation,
    [switch] $SkipExamples,
    [switch] $GuidesOnly,
    # The caller also builds the same libraries with their analyzers, so the module build does not repeat them.
    [switch] $LibrariesAnalyzedSeparately
)

if ($ExportedArtifactsRoot -and -not $PSWriteOfficeRoot) {
    throw 'An exported bundle requires an explicit PSWriteOffice source checkout.'
}
if ($GuidesOnly -and ($ExportedArtifactsRoot -or $SkipDocumentation)) {
    throw 'GuidesOnly writes the documentation alone, so it cannot be combined with an exported bundle or SkipDocumentation.'
}

function Assert-NoSourceLinks {
    param([Parameter(Mandatory)][string] $Root)

    foreach ($item in @(Get-Item -LiteralPath $Root -Force -ErrorAction Stop) +
                     @(Get-ChildItem -LiteralPath $Root -Recurse -Force -ErrorAction Stop)) {
        if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
            throw "The PSWriteOffice source contains a symbolic link or reparse point: '$($item.FullName)'."
        }
    }
}

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Catalog.ps1')
. (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Documentation.ps1')
. (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Bundle.ps1')
. (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Cache.ps1')

function Resolve-RepoRoot {
    param([string] $SiteRootPath, [string] $RequestedRoot)
    $candidate = if ($RequestedRoot) { $RequestedRoot } else {
        Join-Path (Split-Path -Parent $SiteRootPath) 'PowerShell/PSWriteOffice'
    }
    $resolved = (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
    if (-not (Test-Path -LiteralPath (Join-Path $resolved 'PSWriteOffice.psd1') -PathType Leaf)) {
        throw 'The OfficeIMO checkout must contain PowerShell/PSWriteOffice.'
    }
    return $resolved
}

function Resolve-PSWriteOfficeExamplesSource {
    <# Empty or placeholder-only folders cannot replace fallback examples. #>
    param([string[]] $Candidates)

    foreach ($candidate in $Candidates) {
        if (-not (Test-Path -LiteralPath $candidate -PathType Container)) { continue }
        if (Get-ChildItem -LiteralPath $candidate -Recurse -File -Force |
                Where-Object { $_.Length -gt 0 -and $_.Extension -ieq '.ps1' } | Select-Object -First 1) {
            return $candidate
        }
    }
    return $null
}

function Sync-DirectoryContents {
    param(
        [Parameter(Mandatory)]
        [string] $Source,
        [Parameter(Mandatory)]
        [string] $Destination,
        [switch] $PreserveExamples
    )

    New-Item -ItemType Directory -Path $Destination -Force | Out-Null

    $existing = Get-ChildItem -LiteralPath $Destination -Recurse -Force -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending
    foreach ($item in $existing) {
        $relativePath = [System.IO.Path]::GetRelativePath($Destination, $item.FullName)
        if ($PreserveExamples -and ($relativePath -split '[\\/]')[0] -eq 'examples') { continue }
        if ($item.Name -eq '.gitkeep') {
            continue
        }

        Remove-Item -LiteralPath $item.FullName -Force -Recurse -ErrorAction SilentlyContinue
    }

    $sourceItems = Get-ChildItem -LiteralPath $Source -Recurse -Force -ErrorAction SilentlyContinue
    foreach ($item in $sourceItems) {
        $relativePath = [System.IO.Path]::GetRelativePath($Source, $item.FullName)
        if ($PreserveExamples -and ($relativePath -split '[\\/]')[0] -eq 'examples') { continue }
        if ([string]::IsNullOrWhiteSpace($relativePath) -or $relativePath -eq '.') {
            continue
        }

        $targetPath = Join-Path $Destination $relativePath
        if ($item.PSIsContainer) {
            New-Item -ItemType Directory -Path $targetPath -Force | Out-Null
            continue
        }

        New-Item -ItemType Directory -Path (Split-Path -Parent $targetPath) -Force | Out-Null
        Copy-Item -LiteralPath $item.FullName -Destination $targetPath -Force
    }
}

$resolvedSiteRoot = (Resolve-Path -LiteralPath $SiteRoot).Path
$resolvedRepoRoot = Resolve-RepoRoot -SiteRootPath $resolvedSiteRoot -RequestedRoot $PSWriteOfficeRoot
$sourceHead = (& git -C $resolvedRepoRoot rev-parse --verify HEAD).Trim()
if ($LASTEXITCODE -ne 0) { throw 'Cannot identify the OfficeIMO source revision.' }
$powerShellSource = @([pscustomobject]@{ Repo = 'EvotecIT/OfficeIMO'; Ref = $sourceHead })
if ($GuidesOnly) {
    . (Join-Path $PSScriptRoot 'PSWriteOfficeApiDocs.Checkout.ps1')
    Assert-NoSourceLinks -Root $resolvedRepoRoot
    if (-not (Test-CompleteSourceDocumentation -RepositoryRoot $resolvedRepoRoot -SourceCommit $sourceHead)) {
        throw 'The PSWriteOffice guide sources are incomplete in this checkout.'
    }
    $commands = @(Get-ManifestCommandNames -Path (Join-Path $resolvedRepoRoot 'PSWriteOffice.psd1'))
    Write-PSWriteOfficeDocumentation -Destination $resolvedSiteRoot -Snapshot ([pscustomobject]@{
        ModuleRoot = $resolvedRepoRoot
        Module = Import-PowerShellDataFile -LiteralPath (Join-Path $resolvedRepoRoot 'PSWriteOffice.psd1')
        Commands = $commands
    })
    return [pscustomobject]@{ siteRoot = $resolvedSiteRoot; repoRoot = $resolvedRepoRoot; sourceCommit = $sourceHead; documentationUpdated = $true; expectedCommandCount = $commands.Count }
}
if (-not $ExportedArtifactsRoot) {
    Assert-NoSourceLinks -Root $resolvedRepoRoot
    foreach ($snapshotRoot in @('data/apidocs/powershell', 'content/docs/pswriteoffice')) {
        $snapshotPath = Join-Path $resolvedSiteRoot $snapshotRoot
        if (Test-Path -LiteralPath $snapshotPath) { Assert-NoSourceLinks -Root $snapshotPath }
    }
    if (Test-CurrentPSWriteOfficeSnapshot -RepositoryRoot $resolvedRepoRoot -SiteRoot $resolvedSiteRoot `
            -SourceCommit $sourceHead -SkipDocumentation:$SkipDocumentation) {
        $examplesSource = if (-not $SkipExamples) {
            Resolve-PSWriteOfficeExamplesSource -Candidates @((Join-Path $resolvedRepoRoot 'Examples'))
        }
        $updateExamples = -not [string]::IsNullOrWhiteSpace($examplesSource)
        if ($updateExamples) {
            Sync-DirectoryContents -Source $examplesSource `
                -Destination (Join-Path $resolvedSiteRoot 'data/apidocs/powershell/examples')
        }
        $producer = Get-Content -LiteralPath (Join-Path $resolvedSiteRoot 'data/apidocs/powershell/bundle-manifest.json') -Raw | ConvertFrom-Json
        return [pscustomobject]@{
            siteRoot = $resolvedSiteRoot
            repoRoot = $resolvedRepoRoot
            sourceCommit = $producer.sourceCommit
            validatedSourceCommit = $sourceHead
            apiSnapshotSource = 'verified-unchanged-inputs'
            helpUpdated = $false
            commandMetadataUpdated = $false
            documentationUpdated = $false
            examplesUpdated = $updateExamples
        }
    }
}
if (-not $ExportedArtifactsRoot) {
    $outputRoot = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-powershell-api-' + [guid]::NewGuid().ToString('N'))
    $ExportedArtifactsRoot = Join-Path $outputRoot 'artifacts'
    $previousAnalyzedSeparately = $env:OfficeIMOAnalyzedSeparately
    try {
        if ($LibrariesAnalyzedSeparately) { $env:OfficeIMOAnalyzedSeparately = 'true' }
        $null = & (Join-Path $resolvedRepoRoot 'Build/Export-WebsiteArtifacts.ps1') `
            -RepositoryRoot $resolvedRepoRoot -ArtifactsRoot $ExportedArtifactsRoot -BuildOutputRoot $outputRoot -ArtifactsOnly
    } finally {
        $env:OfficeIMOAnalyzedSeparately = $previousAnalyzedSeparately
    }
}
$targetRoot = Join-Path $resolvedSiteRoot 'data\apidocs\powershell'
$targetExamplesPath = Join-Path $targetRoot 'examples'
$targetCatalogPath = Join-Path $resolvedSiteRoot 'data/pswriteoffice_command_catalog.json'
$catalogEvidencePath = Join-Path $targetRoot 'documentation-manifest.json'

New-Item -ItemType Directory -Path $targetRoot -Force | Out-Null
New-Item -ItemType Directory -Path $targetExamplesPath -Force | Out-Null

$summary = [ordered]@{
    siteRoot = $resolvedSiteRoot
    repoRoot = $resolvedRepoRoot
    sourceCommit = $null
    helpSource = $null
    helpUpdated = $false
    manifestSource = $null
    manifestUpdated = $false
    commandMetadataSource = $null
    commandMetadataUpdated = $false
    examplesSource = $null
    examplesUpdated = $false
    documentationSource = $null
    documentationUpdated = $false
    documentationNavigationUpdated = $false
    documentationCatalogSource = $null
    documentationCatalogUpdated = $false
    apiSnapshotSource = $null
    expectedCommandCount = $null
    sourceBundleStatus = $null
}

# Source documents and examples are copied into publishable site content.
# Reject links before reading any source bundle or dereferencing copy inputs.
Assert-NoSourceLinks -Root $resolvedRepoRoot

$sourceArtifactsRoot = if ($ExportedArtifactsRoot) {
    (Resolve-Path -LiteralPath $ExportedArtifactsRoot -ErrorAction Stop).Path
} else { Join-Path $resolvedRepoRoot 'WebsiteArtifacts' }
if (Test-Path -LiteralPath $sourceArtifactsRoot) {
    Assert-NoSourceLinks -Root $sourceArtifactsRoot
}
$websiteArtifactsRoot = Join-Path $sourceArtifactsRoot 'apidocs\powershell'
$resolvedHelpPath = Join-Path $websiteArtifactsRoot 'PSWriteOffice-help.xml'
$resolvedManifestPath = Join-Path $websiteArtifactsRoot 'PSWriteOffice.psd1'
$resolvedCommandMetadataPath = Join-Path $websiteArtifactsRoot 'command-metadata.json'
$authoritativeManifestPath = Join-Path $resolvedRepoRoot 'PSWriteOffice.psd1'
$expectedCommands = @(Get-ManifestCommandNames -Path $authoritativeManifestPath)
$expectedVersion = [version](Import-PowerShellDataFile -LiteralPath $authoritativeManifestPath).ModuleVersion
$summary.expectedCommandCount = $expectedCommands.Count

# Qualify the documentation pair before any API, examples or page writes.
if (-not $SkipDocumentation) {
    $sourceDocumentationPath = Join-Path $resolvedRepoRoot 'Website/content/project-docs/docs'
    $targetDocumentationPath = Join-Path $resolvedSiteRoot 'content/docs/pswriteoffice'
    if (-not (Test-CompleteSourceDocumentation -RepositoryRoot $resolvedRepoRoot -SourceCommit $sourceHead)) {
        throw 'The PSWriteOffice guide sources are incomplete in this checkout.'
    }
    $generatedCatalog = New-DocumentationCatalogSnapshot -RepositoryRoot $resolvedRepoRoot -SourceCommit $sourceHead `
        -SourceRef $powerShellSource[0].Ref -ExpectedVersion $expectedVersion -ExpectedCommandCount $expectedCommands.Count
    $catalogEvidence = $generatedCatalog.Evidence
}

$sourceBundle = Test-ApiBundle `
    -ManifestPath $resolvedManifestPath `
    -HelpPath $resolvedHelpPath `
    -MetadataPath $resolvedCommandMetadataPath `
    -ExpectedCommands $expectedCommands -ExpectedVersion $expectedVersion -ExpectedSourceCommit $sourceHead
$summary.sourceBundleStatus = $sourceBundle.Reason

$gitDirectory = Join-Path $resolvedRepoRoot '.git'
if (Test-Path -LiteralPath $gitDirectory) {
    $summary.sourceCommit = (& git -C $resolvedRepoRoot rev-parse HEAD 2>$null | Select-Object -First 1)
}

if (-not $sourceBundle.Valid) {
    throw "The current OfficeIMO PowerShell API bundle is invalid: $($sourceBundle.Reason)."
}
# A partial API refresh must retain the evidence for the unchanged documentation snapshot.
$documentationEvidenceBytes = if ($SkipDocumentation -and (Test-Path -LiteralPath $catalogEvidencePath -PathType Leaf)) {
    [IO.File]::ReadAllBytes($catalogEvidencePath)
} else { $null }
# Examples have their own source/fallback policy below. API refresh must not
# erase that subtree, including when -SkipExamples is requested.
Sync-DirectoryContents -Source $websiteArtifactsRoot -Destination $targetRoot -PreserveExamples
if ($null -ne $documentationEvidenceBytes) {
    [IO.File]::WriteAllBytes($catalogEvidencePath, $documentationEvidenceBytes)
}
# The module help uses a lowercase suffix; the website's API input has a
# canonical uppercase suffix that must also exist on case-sensitive filesystems.
Rename-Item -LiteralPath (Join-Path $targetRoot 'PSWriteOffice-help.xml') -NewName 'PSWriteOffice-Help.xml'
$summary.sourceCommit = $sourceHead
$summary.helpSource = $resolvedHelpPath
$summary.helpUpdated = $true
$summary.manifestSource = $resolvedManifestPath
$summary.manifestUpdated = $true
$summary.commandMetadataSource = $resolvedCommandMetadataPath
$summary.commandMetadataUpdated = $true
$summary.apiSnapshotSource = 'current-source'

if (-not $SkipExamples) {
    $sourceExamplesPath = Resolve-PSWriteOfficeExamplesSource -Candidates @(
        (Join-Path $resolvedRepoRoot 'Examples'), (Join-Path $websiteArtifactsRoot 'examples'))
    if ($sourceExamplesPath) {
        Sync-DirectoryContents -Source $sourceExamplesPath -Destination $targetExamplesPath
        $summary.examplesSource = $sourceExamplesPath
        $summary.examplesUpdated = $true
    } else {
        Write-Host 'No PSWriteOffice example scripts found in the source or bundle. Keeping the examples from the last run.' -ForegroundColor Yellow
    }
}

if (-not $SkipDocumentation) {
    Sync-DocumentationPages -Source $sourceDocumentationPath -Destination $targetDocumentationPath
    Sync-DocumentationToc -Source $sourceDocumentationPath -TocPath (Join-Path $resolvedSiteRoot 'content/docs/toc.json')
    $summary.documentationNavigationUpdated = $true
    [IO.File]::WriteAllText($targetCatalogPath, $generatedCatalog.Content, [Text.UTF8Encoding]::new($false))
    $summary.documentationSource = $sourceDocumentationPath
    $summary.documentationUpdated = $true
    $summary.documentationCatalogSource = Join-Path $resolvedRepoRoot 'Build/Export-WebsiteDocumentationCatalog.ps1'
    $summary.documentationCatalogUpdated = $true
    $null = Update-PSWriteOfficeCommandCounts -SiteRootPath $resolvedSiteRoot
    Save-DocumentationCatalogEvidence -CatalogPath $targetCatalogPath -EvidencePath $catalogEvidencePath -SiteRootPath $resolvedSiteRoot -Evidence $catalogEvidence
}

[PSCustomObject] $summary
