param(
    [Parameter(Mandatory)]
    [string] $EvidencePath,

    [Parameter(Mandatory)]
    [ValidateSet('windows', 'linux')]
    [string] $Platform,

    [Parameter(Mandatory)]
    [string] $OutputPath,

    [string] $InspectionAssemblyDirectory
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$resolvedEvidencePath = (Resolve-Path -LiteralPath $EvidencePath).Path
$reportPath = if (Test-Path -LiteralPath $resolvedEvidencePath -PathType Container) {
    Join-Path $resolvedEvidencePath 'html-pdf-evidence.json'
} else {
    $resolvedEvidencePath
}
$evidenceRoot = Split-Path -Parent $reportPath
$pathComparison = if ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
    [System.StringComparison]::OrdinalIgnoreCase
} else {
    [System.StringComparison]::Ordinal
}
$report = Get-Content -LiteralPath $reportPath -Raw | ConvertFrom-Json
if ([System.Environment]::Version.Major -lt 10) { throw 'PDF artifact inspection requires PowerShell 7.6 or later, on .NET 10.' }
$inspectionFramework = 'net10.0'
if ([string]::IsNullOrWhiteSpace($InspectionAssemblyDirectory)) {
    $InspectionAssemblyDirectory = Join-Path $PSScriptRoot "../Sources/OfficeIMO.Pdf/bin/Release/$inspectionFramework"
}
$pdfAssemblyPath = Join-Path $InspectionAssemblyDirectory 'OfficeIMO.Pdf.dll'
$coreAssemblyPath = Join-Path $InspectionAssemblyDirectory 'OfficeIMO.Core.dll'
if (-not (Test-Path -LiteralPath $pdfAssemblyPath -PathType Leaf) -or
    -not (Test-Path -LiteralPath $coreAssemblyPath -PathType Leaf)) {
    throw "HTML/PDF artifact evidence requires a Release $inspectionFramework OfficeIMO.Pdf build for independent PDF and preview inspection."
}
Add-Type -Path (Resolve-Path -LiteralPath $coreAssemblyPath).Path
Add-Type -Path (Resolve-Path -LiteralPath $pdfAssemblyPath).Path

if (($report.schemaVersion -isnot [int] -and $report.schemaVersion -isnot [long]) -or
     $report.schemaVersion -ne 4 -or
    [string] $report.scale -ne 'High' -or
    ($report.iterations -isnot [int] -and $report.iterations -isnot [long]) -or
    $report.iterations -lt 3) {
    throw 'HTML/PDF artifact evidence must be a schema-v4 High-scale run with at least three iterations.'
}
if ($null -eq $report.PSObject.Properties['allEnginesComparable'] -or
    $report.allEnginesComparable -isnot [bool] -or
    $report.allEnginesComparable -ne $true) {
    throw 'HTML/PDF artifact evidence has not admitted the aggregate comparison.'
}

$expectedPageCount = [int] $report.input.expectedPageCount
$expectedReportMarkerCount = [int] $report.input.expectedReportMarkerCount
if ($expectedPageCount -lt 1 -or $expectedReportMarkerCount -lt 1) {
    throw 'HTML/PDF artifact evidence input must declare positive expected page and report-marker counts.'
}

function ConvertTo-SemanticToken {
    param([Parameter(Mandatory)][string] $Value)

    return [regex]::Replace(
        [System.Net.WebUtility]::HtmlDecode($Value).ToUpperInvariant(),
        '[^\p{L}\p{Nd}]',
        [string]::Empty,
        [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
}

function Get-RequiredSemanticFragments {
    param([Parameter(Mandatory)][string] $HtmlPath)

    $html = Get-Content -LiteralPath $HtmlPath -Raw -Encoding UTF8
    $fragments = [System.Collections.Generic.Dictionary[string, int]]::new(
        [System.StringComparer]::Ordinal)
    $addFragment = {
        param([string] $Value)

        $withoutTags = [regex]::Replace(
            $Value,
            '<[^>]+>',
            [string]::Empty,
            [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
        $fragment = ConvertTo-SemanticToken $withoutTags
        if ([string]::IsNullOrWhiteSpace($fragment)) { return }
        $currentCount = 0
        if ($fragments.TryGetValue($fragment, [ref] $currentCount)) {
            $fragments[$fragment] = $currentCount + 1
        } else {
            $fragments[$fragment] = 1
        }
    }

    foreach ($match in [regex]::Matches(
            $html,
            '<(?<tag>h1|p)\b[^>]*>(?<value>.*?)</\k<tag>>',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
                [System.Text.RegularExpressions.RegexOptions]::Singleline -bor
                [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)) {
        & $addFragment $match.Groups['value'].Value
    }
    foreach ($row in [regex]::Matches(
            $html,
            '<tr\b[^>]*>(?<value>.*?)</tr>',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
                [System.Text.RegularExpressions.RegexOptions]::Singleline -bor
                [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)) {
        $cells = @(
            foreach ($cell in [regex]::Matches(
                    $row.Groups['value'].Value,
                    '<t[dh]\b[^>]*>(?<value>.*?)</t[dh]>',
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor
                        [System.Text.RegularExpressions.RegexOptions]::Singleline -bor
                        [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)) {
                $cell.Groups['value'].Value
            }
        )
        if ($cells.Count -gt 0) { & $addFragment ($cells -join [string]::Empty) }
    }

    if ($fragments.Count -lt 1) {
        throw 'HTML/PDF artifact evidence input did not expose required narrative or table content.'
    }
    return ,$fragments
}

function Assert-SourceProvenance {
    param(
        [Parameter(Mandatory)][string] $Subject,
        [Parameter(Mandatory)][object] $Provenance,
        [switch] $RequireSource
    )

    $kind = [string] $Provenance.kind
    if ($RequireSource -and $kind -ne 'source') {
        throw "HTML/PDF artifact evidence requires source provenance for $Subject."
    }
    if ($kind -eq 'source' -and
        ([string] $Provenance.commit -notmatch '^[0-9a-fA-F]{40}$' -or
         $Provenance.worktreeClean -ne $true)) {
        throw "HTML/PDF artifact evidence requires a clean 40-character source commit for $Subject."
    }
}

if ($null -eq $report.provenance -or $null -eq $report.provenance.officeIMO -or
    $null -eq $report.provenance.htmlTinkerX) {
    throw 'HTML/PDF artifact evidence is missing producer provenance.'
}
Assert-SourceProvenance -Subject 'OfficeIMO' -Provenance $report.provenance.officeIMO -RequireSource
Assert-SourceProvenance -Subject 'HtmlTinkerX' -Provenance $report.provenance.htmlTinkerX

$expectedOsFamily = $Platform -eq 'windows' ? 'Windows' : 'Linux'
$reportedOsFamily = [string] $report.environment.osFamily
$osDescription = [string] $report.environment.osDescription
$actualOsFamily = if ($reportedOsFamily -in @('Windows', 'Linux', 'macOS')) {
    $reportedOsFamily
} elseif ($osDescription -match '(?i)windows') {
    'Windows'
} elseif ($osDescription -match '(?i)darwin|mac\s*os|osx') {
    'macOS'
} elseif ($osDescription -match '(?i)\blinux\b|\bubuntu\b|\bdebian\b|\balpine\b|\bfedora\b|\brhel\b|\bcentos\b|\barch\b|\bsuse\b') {
    'Linux'
} else {
    'Unknown'
}
if ($actualOsFamily -ne $expectedOsFamily -or
    [string]::IsNullOrWhiteSpace($osDescription) -or
    [string]::IsNullOrWhiteSpace([string] $report.environment.externalRasterizer)) {
    throw "HTML/PDF artifact evidence is not a $expectedOsFamily run with an external rasterizer."
}

$expectedEngines = @('Chromium', 'ITextPdfHtml', 'OfficeIMO', 'PeachPDF', 'PdfPecker')
$expectedCancellation = @{
    Chromium = @{ Supports = $true; Status = 'Passed' }
    OfficeIMO = @{ Supports = $true; Status = 'Passed' }
    ITextPdfHtml = @{ Supports = $false; Status = 'Unsupported' }
    PeachPDF = @{ Supports = $false; Status = 'Unsupported' }
    PdfPecker = @{ Supports = $true; Status = 'Passed' }
}
$engines = @($report.engines)
$actualEngines = @($engines | ForEach-Object { [string] $_.engine } | Sort-Object)
if ($engines.Count -ne $expectedEngines.Count -or
    @(Compare-Object -ReferenceObject $expectedEngines -DifferenceObject $actualEngines).Count -ne 0) {
    throw 'HTML/PDF artifact evidence must contain exactly the required Chromium, ITextPdfHtml, OfficeIMO, PeachPDF, and PdfPecker engines.'
}

foreach ($engine in $engines) {
    $engineName = [string] $engine.engine
    $admissionProperties = @('status', 'requestedIterations', 'notRunAfterRejection', 'timingComparable', 'memoryComparable', 'failures', 'determinism')
    if (@($admissionProperties | Where-Object { $null -eq $engine.PSObject.Properties[$_] -or $null -eq $engine.PSObject.Properties[$_].Value }).Count -gt 0 -or
        [string] $engine.status -cne 'Passed' -or
        ($engine.requestedIterations -isnot [int] -and $engine.requestedIterations -isnot [long]) -or
        $engine.requestedIterations -ne $report.iterations -or
        ($engine.notRunAfterRejection -isnot [int] -and $engine.notRunAfterRejection -isnot [long]) -or
        $engine.notRunAfterRejection -ne 0 -or
        $engine.timingComparable -isnot [bool] -or $engine.timingComparable -ne $true -or
        $engine.memoryComparable -isnot [bool] -or $engine.memoryComparable -ne $true -or
        $engine.failures -isnot [array] -or @($engine.failures).Count -ne 0 -or
        $null -eq $engine.determinism) {
        throw "HTML/PDF artifact evidence engine '$engineName' is not admitted as a complete comparable run."
    }
    if ($engineName -eq 'PdfPecker') {
        $package = $engine.PSObject.Properties['package']
        if ($null -eq $package -or $null -eq $package.Value -or
            [string] $package.Value.id -cne 'PdfPecker' -or
            [string] $package.Value.version -cne '1.16.0' -or
            [string] $package.Value.sourceCommit -notmatch '^[0-9a-f]{40}$' -or
            [string] $package.Value.license -cne 'MIT AND OFL-1.1 AND Bitstream-Vera AND APAFML AND BSD-3-Clause AND MIT-Modern-Variant AND Unicode-3.0 AND FSFAP AND LPPL-1.3c' -or
            [string] $package.Value.licenseSha256 -notmatch '^[0-9a-f]{64}$' -or
            [string] $package.Value.thirdPartyNoticesSha256 -notmatch '^[0-9a-f]{64}$' -or
            [string] $package.Value.packageSha512 -notmatch '^[A-Za-z0-9+/]{86}==$') {
            throw 'HTML/PDF artifact evidence lacks the exact PdfPecker package and license identity.'
        }
    }
    $outputs = @($engine.outputs)
    $iterations = @($outputs | ForEach-Object { [int] $_.iteration } | Sort-Object -Unique)
    $expectedIterations = @(1..([int] $report.iterations))
    if (@($outputs | Where-Object { $_.iteration -isnot [int] -and $_.iteration -isnot [long] }).Count -gt 0 -or
        $outputs.Count -ne [int] $report.iterations -or
        $iterations.Count -ne $expectedIterations.Count -or
        @(Compare-Object -ReferenceObject $expectedIterations -DifferenceObject $iterations).Count -ne 0) {
        throw "HTML/PDF artifact evidence engine '$engineName' must contain exactly one output for every declared iteration."
    }

    $cancellation = $expectedCancellation[$engineName]
    $requiresInFlightCancellation = $cancellation.Supports -eq $true
    if ($engine.cancellation.apiSupportsCancellation -ne $cancellation.Supports -or
        [string] $engine.cancellation.status -ne $cancellation.Status -or
        ($requiresInFlightCancellation -and
            [string] $engine.cancellation.detail -notmatch '(?i)\bin-flight\b.*\bcancelled in \d+(?:\.\d+)? ms\b') -or
        $engine.memoryComparable -ne $true) {
        throw "HTML/PDF artifact evidence engine '$engineName' does not satisfy the cancellation, memory, and determinism contract."
    }

    foreach ($output in $outputs) {
        $memory = $output.processTreeMemory
        if ($null -eq $memory -or
            [int] $memory.sampleCount -lt 1 -or
            [int] $memory.minimumObservedProcessCount -lt 1 -or
            ($engineName -eq 'Chromium' -and [int] $memory.maximumObservedProcessCount -le 1)) {
            throw "HTML/PDF artifact evidence engine '$engineName' contains output without comparable process-tree memory evidence."
        }
        $contract = $output.contract
        if ($null -eq $contract -or
            [int] $contract.pageCount -ne $expectedPageCount -or
            [int] $contract.textLength -lt 1 -or
            [int] $contract.reportMarkerCount -ne $expectedReportMarkerCount -or
            $contract.tagged -ne $true -or
            $contract.marked -ne $true -or
            [string]::IsNullOrWhiteSpace([string] $contract.catalogLanguage) -or
            [int] $contract.structureElementCount -lt 1 -or
            [int] $contract.markedContentReferenceCount -lt 1 -or
            [int] $contract.parentTreeEntryCount -lt 1 -or
            $contract.hasDocumentStructureElement -ne $true -or
            $contract.figuresHaveAlternateText -ne $true -or
            [string] $output.semanticSha256 -notmatch '^[0-9a-f]{64}$') {
            throw "HTML/PDF artifact evidence engine '$engineName' contains an output without the required semantic and tagged-PDF contract."
        }
    }
}

function Assert-PdfArtifactContract {
    param(
        [Parameter(Mandatory)][string] $RelativePath,
        [Parameter(Mandatory)][int] $ExpectedPageCount,
        [Parameter(Mandatory)][int] $ExpectedReportMarkerCount,
        [Parameter(Mandatory)][object] $ExpectedContract,
        [Parameter(Mandatory)][System.Collections.Generic.Dictionary[string, int]] $RequiredSemanticFragments
    )

    $pdfInfo = @(Get-Command pdfinfo -CommandType Application -ErrorAction SilentlyContinue) | Select-Object -First 1
    $pdfToText = @(Get-Command pdftotext -CommandType Application -ErrorAction SilentlyContinue) | Select-Object -First 1
    if ($null -eq $pdfInfo -or $null -eq $pdfToText) {
        throw 'HTML/PDF artifact evidence requires executable pdfinfo and pdftotext validators.'
    }

    $fullPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot $RelativePath))
    $pdfInfoOutput = @(& $pdfInfo.Source $fullPath 2>&1)
    if ($LASTEXITCODE -ne 0) {
        throw "Executable PDF validation failed for artifact: $RelativePath"
    }
    $pageMatch = [regex]::Match(
        ($pdfInfoOutput -join "`n"),
        '(?m)^Pages:\s+(?<count>\d+)\s*$')
    if (-not $pageMatch.Success -or
        [int] $pageMatch.Groups['count'].Value -ne $ExpectedPageCount) {
        throw "Executable PDF validation found an unexpected page count for artifact: $RelativePath"
    }

    $pdfBytes = [System.IO.File]::ReadAllBytes($fullPath)
    $documentInfo = [OfficeIMO.Pdf.PdfDocument]::Load($pdfBytes).Inspect()
    $tagged = $documentInfo.TaggedContent
    $actualTypeCounts = if ($null -eq $tagged) {
        [string]::Empty
    } else {
        (@($tagged.StructureTypeCounts.GetEnumerator() |
                Sort-Object Key |
                ForEach-Object { "$($_.Key):$($_.Value)" }) -join ',')
    }
    $expectedTypeCounts = if ($null -eq $ExpectedContract.structureTypeCounts) {
        [string]::Empty
    } else {
        (@($ExpectedContract.structureTypeCounts.PSObject.Properties |
                Sort-Object Name |
                ForEach-Object { "$($_.Name):$($_.Value)" }) -join ',')
    }
    if ($documentInfo.HasTaggedContent -ne [bool] $ExpectedContract.tagged -or
        $null -eq $tagged -or
        $tagged.Marked -ne [bool] $ExpectedContract.marked -or
        -not [string]::Equals(
            [string] $documentInfo.CatalogLanguage,
            [string] $ExpectedContract.catalogLanguage,
            [System.StringComparison]::OrdinalIgnoreCase) -or
        $tagged.StructureElementCount -ne [int] $ExpectedContract.structureElementCount -or
        $tagged.MarkedContentReferenceCount -ne [int] $ExpectedContract.markedContentReferenceCount -or
        $tagged.ParentTreeEntryCount -ne [int] $ExpectedContract.parentTreeEntryCount -or
        $tagged.HasDocumentStructureElement -ne [bool] $ExpectedContract.hasDocumentStructureElement -or
        $tagged.FiguresHaveAlternateText -ne [bool] $ExpectedContract.figuresHaveAlternateText -or
        $actualTypeCounts -ne $expectedTypeCounts) {
        throw "Independent PDF inspection contradicted the tagged-PDF contract for artifact: $RelativePath"
    }

    $textPath = Join-Path ([System.IO.Path]::GetTempPath()) (
        'officeimo-html-pdf-evidence-' + [Guid]::NewGuid().ToString('N') + '.txt')
    try {
        $null = & $pdfToText.Source -enc UTF-8 $fullPath $textPath 2>&1
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $textPath -PathType Leaf)) {
            throw "Executable PDF text validation failed for artifact: $RelativePath"
        }
        $text = Get-Content -LiteralPath $textPath -Raw
        $normalizedText = [regex]::Replace(
            $text.ToUpperInvariant(),
            '[^\p{L}\p{Nd}]',
            [string]::Empty,
            [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
        $actualMarkerCount = [regex]::Matches(
            $normalizedText,
            [regex]::Escape('BENCHMARKREPORT'),
            [System.Text.RegularExpressions.RegexOptions]::CultureInvariant).Count
        if ($actualMarkerCount -ne $ExpectedReportMarkerCount) {
            throw "Executable PDF validation found an unexpected report-marker count for artifact: $RelativePath"
        }
        foreach ($entry in $RequiredSemanticFragments.GetEnumerator()) {
            $actualCount = [regex]::Matches(
                $normalizedText,
                [regex]::Escape($entry.Key),
                [System.Text.RegularExpressions.RegexOptions]::CultureInvariant).Count
            if ($actualCount -lt $entry.Value) {
                throw "Executable PDF validation did not preserve required scenario content '$($entry.Key)' for artifact: $RelativePath"
            }
        }

        $semanticText = [regex]::Replace(
            $text.Normalize([System.Text.NormalizationForm]::FormC).Trim(),
            '\s+',
            ' ',
            [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
        return [Convert]::ToHexString(
            [System.Security.Cryptography.SHA256]::HashData(
                [System.Text.Encoding]::UTF8.GetBytes($semanticText))).ToLowerInvariant()
    } finally {
        if (Test-Path -LiteralPath $textPath -PathType Leaf) {
            Remove-Item -LiteralPath $textPath -Force
        }
    }
}

function Test-PngDecode {
    param(
        [Parameter(Mandatory)][byte[]] $Bytes,
        [ref] $Image
    )
    # The PNG signature check keeps this a PNG check; the raster decoder itself also accepts other formats.
    $signature = [byte[]](0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A)
    if ($Bytes.Length -lt $signature.Length) { return $false }
    for ($i = 0; $i -lt $signature.Length; $i++) {
        if ($Bytes[$i] -ne $signature[$i]) { return $false }
    }
    $decoded = $null
    if (-not [OfficeIMO.Drawing.OfficeRasterImage]::TryLoad([System.ReadOnlyMemory[byte]]::new($Bytes), [ref] $decoded) -or $null -eq $decoded) {
        return $false
    }
    $Image.Value = $decoded
    return $true
}

function Assert-PngPreview {
    param(
        [Parameter(Mandatory)][string] $RelativePath,
        [Parameter(Mandatory)][int] $ExpectedWidth,
        [Parameter(Mandatory)][int] $ExpectedHeight
    )
    $fullPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot $RelativePath))
    $bytes = [System.IO.File]::ReadAllBytes($fullPath)
    $image = $null
    if (-not (Test-PngDecode -Bytes $bytes -Image ([ref] $image)) -or
        $null -eq $image -or
        $image.Width -ne $ExpectedWidth -or
        $image.Height -ne $ExpectedHeight) {
        throw "Visual evidence is not a decodable PNG with the declared dimensions: $RelativePath"
    }
}

function Assert-ManagedPreviewMatchesPdf {
    param(
        [Parameter(Mandatory)][string] $PdfRelativePath,
        [Parameter(Mandatory)][object] $Preview
    )
    $pdfPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot $PdfRelativePath))
    $options = [OfficeIMO.Pdf.PdfImageExportOptions]::new()
    $options.PageSelector = [OfficeIMO.OfficePageSelector]::Parse('1')
    $options.Scale = 120 / 96
    $options.ContinueOnError = $false
    $options.MaxOutputs = 1
    $rendered = @([OfficeIMO.Pdf.PdfDocument]::Load([System.IO.File]::ReadAllBytes($pdfPath)).Render.Pages($options))
    if ($rendered.Count -ne 1 -or $null -eq $rendered[0].Bytes) {
        throw "Independent managed rendering failed for artifact: $PdfRelativePath"
    }

    $previewPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot ([string] $Preview.relativePath)))
    $expectedImage = $null
    $actualImage = $null
    if (-not (Test-PngDecode -Bytes ([System.IO.File]::ReadAllBytes($previewPath)) -Image ([ref] $expectedImage)) -or
        $null -eq $expectedImage -or
        -not (Test-PngDecode -Bytes $rendered[0].Bytes -Image ([ref] $actualImage)) -or
        $null -eq $actualImage) {
        throw "Managed preview comparison could not decode page-one rendering of artifact: $PdfRelativePath"
    }

    $expectedPixels = $expectedImage.GetPixels()
    $actualPixels = $actualImage.GetPixels()
    $expectedPixelHash = [Convert]::ToHexString(
        [System.Security.Cryptography.SHA256]::HashData($expectedPixels))
    $actualPixelHash = [Convert]::ToHexString(
        [System.Security.Cryptography.SHA256]::HashData($actualPixels))
    if ($rendered[0].Width -ne [int] $Preview.width -or
        $rendered[0].Height -ne [int] $Preview.height -or
        $expectedImage.Width -ne $actualImage.Width -or
        $expectedImage.Height -ne $actualImage.Height -or
        $expectedPixels.Length -ne $actualPixels.Length -or
        -not [string]::Equals(
            $expectedPixelHash,
            $actualPixelHash,
            [System.StringComparison]::Ordinal)) {
        throw "Managed preview does not match an independent page-one rendering of artifact: $PdfRelativePath"
    }
}

function Assert-ExternalPreviewMatchesPdf {
    param(
        [Parameter(Mandatory)][string] $PdfRelativePath,
        [Parameter(Mandatory)][object] $Preview
    )
    $pdfToPpm = @(Get-Command pdftoppm -CommandType Application -ErrorAction SilentlyContinue) | Select-Object -First 1
    if ($null -eq $pdfToPpm) {
        throw 'HTML/PDF artifact evidence requires executable pdftoppm preview validation.'
    }
    $pdfPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot $PdfRelativePath))
    $temporaryPrefix = Join-Path ([System.IO.Path]::GetTempPath()) (
        'officeimo-html-pdf-preview-' + [Guid]::NewGuid().ToString('N'))
    $temporaryPng = $temporaryPrefix + '.png'
    try {
        $null = & $pdfToPpm.Source -f 1 -l 1 -singlefile -png -r 120 $pdfPath $temporaryPrefix 2>&1
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $temporaryPng -PathType Leaf)) {
            throw "Independent external rendering failed for artifact: $PdfRelativePath"
        }
        $actualHash = (Get-FileHash -LiteralPath $temporaryPng -Algorithm SHA256).Hash.ToLowerInvariant()
        if (-not [string]::Equals($actualHash, [string] $Preview.sha256, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "External preview does not match an independent page-one rendering of artifact: $PdfRelativePath"
        }
    } finally {
        if (Test-Path -LiteralPath $temporaryPng -PathType Leaf) {
            Remove-Item -LiteralPath $temporaryPng -Force
        }
    }
}

$artifacts = [System.Collections.Generic.List[object]]::new()
$pathComparer = if ($pathComparison -eq [System.StringComparison]::OrdinalIgnoreCase) {
    [System.StringComparer]::OrdinalIgnoreCase
} else {
    [System.StringComparer]::Ordinal
}
$validatedArtifactPaths = [System.Collections.Generic.HashSet[string]]::new($pathComparer)
function Assert-NoArtifactPathLinks {
    param(
        [Parameter(Mandatory)][string] $RootPath,
        [Parameter(Mandatory)][string] $FullPath,
        [Parameter(Mandatory)][string] $RelativePath
    )

    $rootPathFull = [System.IO.Path]::GetFullPath($RootPath).TrimEnd(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar)
    $relativeFromRoot = [System.IO.Path]::GetRelativePath($rootPathFull, $FullPath)
    $currentPath = $rootPathFull
    $pathsToInspect = [System.Collections.Generic.List[string]]::new()
    $pathsToInspect.Add($currentPath)
    foreach ($segment in $relativeFromRoot.Split(
            [char[]]@(
                [System.IO.Path]::DirectorySeparatorChar,
                [System.IO.Path]::AltDirectorySeparatorChar),
            [System.StringSplitOptions]::RemoveEmptyEntries)) {
        $currentPath = Join-Path $currentPath $segment
        $pathsToInspect.Add($currentPath)
    }

    foreach ($path in $pathsToInspect) {
        $item = Get-Item -LiteralPath $path -Force
        $isReparsePoint = ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0
        $isLink = $item.PSObject.Properties.Name -contains 'LinkType' -and
            -not [string]::IsNullOrWhiteSpace([string] $item.LinkType)
        if ($isReparsePoint -or $isLink) {
            throw "Artifact path contains a symbolic link or reparse point: $RelativePath"
        }
    }
}

function Add-ValidatedArtifact {
    param(
        [Parameter(Mandatory)][string] $Kind,
        [Parameter(Mandatory)][string] $RelativePath,
        [Parameter(Mandatory)][long] $ExpectedSize,
        [Parameter(Mandatory)][string] $ExpectedSha256
    )

    $fullPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot $RelativePath))
    $rootPrefix = [System.IO.Path]::GetFullPath($evidenceRoot).TrimEnd(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar) + [System.IO.Path]::DirectorySeparatorChar
    if (-not $fullPath.StartsWith($rootPrefix, $pathComparison)) {
        throw "Artifact path escapes the evidence root: $RelativePath"
    }
    if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
        throw "Artifact is missing: $RelativePath"
    }
    Assert-NoArtifactPathLinks `
        -RootPath $evidenceRoot `
        -FullPath $fullPath `
        -RelativePath $RelativePath

    $item = Get-Item -LiteralPath $fullPath
    $actualHash = (Get-FileHash -LiteralPath $fullPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($item.Length -ne $ExpectedSize -or
        -not [string]::Equals($actualHash, $ExpectedSha256, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Artifact size or SHA-256 does not match the evidence report: $RelativePath"
    }
    $validatedArtifactPaths.Add($fullPath) | Out-Null

    $artifacts.Add([ordered]@{
            kind = $Kind
            relativePath = $RelativePath.Replace('\', '/')
            sizeBytes = $item.Length
            sha256 = $actualHash
        }) | Out-Null
    return $actualHash
}

$null = Add-ValidatedArtifact `
    -Kind 'input' `
    -RelativePath ([string] $report.input.relativePath) `
    -ExpectedSize ([long] $report.input.sizeBytes) `
    -ExpectedSha256 ([string] $report.input.sha256)
$inputFullPath = [System.IO.Path]::GetFullPath((Join-Path $evidenceRoot ([string] $report.input.relativePath)))
$requiredSemanticFragments = Get-RequiredSemanticFragments -HtmlPath $inputFullPath

foreach ($engine in $engines) {
    $byteHashes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $semanticHashes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $managedVisualHashes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $externalVisualHashes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($output in @($engine.outputs)) {
        $byteHashes.Add((Add-ValidatedArtifact `
            -Kind ("pdf:$($engine.engine)") `
            -RelativePath ([string] $output.relativePath) `
            -ExpectedSize ([long] $output.sizeBytes) `
            -ExpectedSha256 ([string] $output.sha256))) | Out-Null
        $semanticHashes.Add((Assert-PdfArtifactContract `
            -RelativePath ([string] $output.relativePath) `
            -ExpectedPageCount ([int] $output.contract.pageCount) `
            -ExpectedReportMarkerCount ([int] $output.contract.reportMarkerCount) `
            -ExpectedContract $output.contract `
            -RequiredSemanticFragments $requiredSemanticFragments)) | Out-Null
        $managedVisualHashes.Add((Add-ValidatedArtifact `
            -Kind ("managed-preview:$($engine.engine)") `
            -RelativePath ([string] $output.managedVisual.relativePath) `
            -ExpectedSize ([long] $output.managedVisual.sizeBytes) `
            -ExpectedSha256 ([string] $output.managedVisual.sha256))) | Out-Null
        Assert-PngPreview `
            -RelativePath ([string] $output.managedVisual.relativePath) `
            -ExpectedWidth ([int] $output.managedVisual.width) `
            -ExpectedHeight ([int] $output.managedVisual.height)
        Assert-ManagedPreviewMatchesPdf `
            -PdfRelativePath ([string] $output.relativePath) `
            -Preview $output.managedVisual
        if ($null -eq $output.externalVisual) {
            throw "External visual evidence is missing for $($engine.engine) iteration $($output.iteration)."
        }
        $externalVisualHashes.Add((Add-ValidatedArtifact `
            -Kind ("external-preview:$($engine.engine)") `
            -RelativePath ([string] $output.externalVisual.relativePath) `
            -ExpectedSize ([long] $output.externalVisual.sizeBytes) `
            -ExpectedSha256 ([string] $output.externalVisual.sha256))) | Out-Null
        Assert-PngPreview `
            -RelativePath ([string] $output.externalVisual.relativePath) `
            -ExpectedWidth ([int] $output.externalVisual.width) `
            -ExpectedHeight ([int] $output.externalVisual.height)
        Assert-ExternalPreviewMatchesPdf `
            -PdfRelativePath ([string] $output.relativePath) `
            -Preview $output.externalVisual
    }

    $determinism = $engine.determinism
    $actualExact = $byteHashes.Count -eq 1
    $actualSemantic = $semanticHashes.Count -eq 1
    $actualManaged = $managedVisualHashes.Count -eq 1
    $actualExternal = $externalVisualHashes.Count -eq 1
    if ($null -eq $determinism -or
        $determinism.exactBytesIdentical -ne $actualExact -or
        $determinism.semanticOutputIdentical -ne $actualSemantic -or
        $determinism.managedVisualPreviewIdentical -ne $actualManaged -or
        $determinism.externalVisualPreviewIdentical -ne $actualExternal -or
        [int] $determinism.uniqueByteHashCount -ne $byteHashes.Count -or
        [int] $determinism.uniqueSemanticHashCount -ne $semanticHashes.Count -or
        [int] $determinism.uniqueManagedVisualHashCount -ne $managedVisualHashes.Count -or
        [int] $determinism.uniqueExternalVisualHashCount -ne $externalVisualHashes.Count -or
        ([string] $engine.engine -eq 'OfficeIMO' -and -not $actualExact) -or
        -not $actualSemantic -or -not $actualManaged -or -not $actualExternal) {
        throw "HTML/PDF artifact evidence engine '$($engine.engine)' does not satisfy the determinism contract derived from its validated hashes."
    }
}

$orderedArtifacts = @($artifacts | Sort-Object { $_.relativePath })
if (@($orderedArtifacts | Group-Object { $_.relativePath } | Where-Object { $_.Count -ne 1 }).Count -ne 0) {
    throw 'HTML/PDF artifact evidence contains duplicate artifact paths.'
}
$manifestText = ($orderedArtifacts | ForEach-Object {
        "$($_.kind)|$($_.relativePath)|$($_.sizeBytes)|$($_.sha256)"
    }) -join "`n"
$manifestBytes = [System.Text.Encoding]::UTF8.GetBytes($manifestText)
$manifestHash = [Convert]::ToHexString(
    [System.Security.Cryptography.SHA256]::HashData($manifestBytes)).ToLowerInvariant()

$summary = [ordered]@{
    schemaVersion = 1
    format = 'officeimo.html-pdf-artifact-evidence-summary'
    platform = $Platform
    artifactBundle = [ordered]@{
        artifactCount = $orderedArtifacts.Count
        totalBytes = [long] (@($orderedArtifacts | ForEach-Object { $_.sizeBytes } | Measure-Object -Sum).Sum)
        manifestSha256 = $manifestHash
        artifacts = $orderedArtifacts
    }
    report = $report
}

$resolvedOutputPath = [System.IO.Path]::GetFullPath($OutputPath)
if ([string]::Equals($resolvedOutputPath, [System.IO.Path]::GetFullPath($reportPath), $pathComparison) -or
    $validatedArtifactPaths.Contains($resolvedOutputPath)) {
    throw 'The artifact evidence summary output cannot overwrite the report or a validated input artifact.'
}
New-Item -ItemType Directory -Path (Split-Path -Parent $resolvedOutputPath) -Force | Out-Null
$json = ($summary | ConvertTo-Json -Depth 100).Replace("`r`n", "`n") + "`n"
[System.IO.File]::WriteAllText($resolvedOutputPath, $json, [System.Text.UTF8Encoding]::new($false))
Write-Host "Validated HTML/PDF artifact evidence summary written to '$resolvedOutputPath'."
