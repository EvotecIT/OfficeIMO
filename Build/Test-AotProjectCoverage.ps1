[CmdletBinding()]
param(
    [string] $RepositoryRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path,
    [string] $CatalogPath = '',
    [string] $JsonOutputPath = ''
)

$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($CatalogPath)) {
    # The catalog is generated and not committed, so a plain checkout builds it here.
    $CatalogPath = Join-Path $RepositoryRoot 'Website/data/documentation_catalog.json'
    $null = & (Join-Path $RepositoryRoot 'Website/scripts/Build-DocumentationCatalog.ps1') -RepositoryRoot $RepositoryRoot -SiteRoot (Join-Path $RepositoryRoot 'Website') -OutputPath $CatalogPath
}

$libraryHostPath = Join-Path $RepositoryRoot 'Sources\OfficeIMO.All.AotSmoke\OfficeIMO.All.AotSmoke.csproj'
[xml] $libraryHost = Get-Content -LiteralPath $libraryHostPath -Raw

$referencedLibraries = @($libraryHost.Project.ItemGroup.ProjectReference |
    Where-Object { [string] $_.ReferenceOutputAssembly -ne 'false' } |
    ForEach-Object { [string] $_.Include } |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Replace('\', '/')) } |
    Sort-Object -Unique)
$rootedLibraries = @($libraryHost.Project.ItemGroup.TrimmerRootAssembly |
    ForEach-Object { [string] $_.Include } |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    Sort-Object -Unique)
$securityHostPath = Join-Path $RepositoryRoot 'Sources\OfficeIMO.Security.AotSmoke\OfficeIMO.Security.AotSmoke.csproj'
[xml] $securityHost = Get-Content -LiteralPath $securityHostPath -Raw
$securityRootedLibraries = @($securityHost.Project.ItemGroup.ProjectReference |
    ForEach-Object { [string] $_.Include } |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Replace('\', '/')) } |
    Sort-Object -Unique)
$c2paHostPath = Join-Path $RepositoryRoot 'Sources\OfficeIMO.Provenance.C2pa.AotSmoke\OfficeIMO.Provenance.C2pa.AotSmoke.csproj'
[xml] $c2paHost = Get-Content -LiteralPath $c2paHostPath -Raw
$c2paRootedLibraries = @($c2paHost.Project.ItemGroup.ProjectReference |
    ForEach-Object { [string] $_.Include } |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Replace('\', '/')) } |
    Sort-Object -Unique)
$fullyRootedLibraries = @($rootedLibraries + $securityRootedLibraries + $c2paRootedLibraries | Sort-Object -Unique)
$boundedLibraries = @($referencedLibraries | Where-Object { $_ -notin $rootedLibraries })

$nativeTools = @(
    [ordered]@{
        name = 'OfficeIMO.Tool'
        evidence = 'The unified native executable starts and exposes namespaced HTML, Reader, and Markup commands.'
    }
)
$nativeLibraries = @(
    [ordered]@{
        name = 'OfficeIMO.Studio.Native'
        evidence = 'The Studio engine publishes as a NativeAOT shared library and completes the open, render, rotate, undo, redo and save journey through its C interface.'
    }
)
$nativeWorkflowProfiles = @(
    foreach ($name in @(
        'OfficeIMO.Reporting'
        'OfficeIMO.Reporting.Crystal'
        'OfficeIMO.Reporting.Csv'
        'OfficeIMO.Reporting.Excel'
        'OfficeIMO.Reporting.Html'
        'OfficeIMO.Reporting.Pdf'
        'OfficeIMO.Reporting.Rdl'
        'OfficeIMO.Reporting.Rtf'
        'OfficeIMO.Reporting.Word'
    )) {
        [ordered]@{
            name = $name
            evidence = 'Build/Reporting/Consumer runs as a Windows x64 .NET 10 NativeAOT application using packaged libraries. It renders RegionalSales RDLC to PDF, HTML, Word, RTF, CSV and both workbook profiles. The optional Crystal run uses a caller-supplied saved order summary. This covers those paths only.'
        }
    }
    [ordered]@{
        name = 'OfficeIMO.Drawing.ImageIO'
        evidence = 'Build/Verification/HeicSmoke publishes and runs as a macOS arm64 .NET 10 NativeAOT host. It decodes three HEIC fixtures through Core composition and the explicit Apple codec, then compares rendered PDFs with independent full-file ImageIO references. This bounded profile does not qualify the full API surface, .NET 8 NativeAOT, iOS devices or other platforms.'
    }
    [ordered]@{
        name = 'OfficeIMO.Workflows.IWork'
        evidence = 'A dedicated macOS arm64 .NET 10 NativeAOT host has bounded Pages body/list and Keynote image PDF evidence with caller-supplied portable fonts, a synthetic unpadded Numbers control, rejection and atomic cancellation. The smoke also exercises a native Numbers source with cell insets on the worksheet canvas and rejects a layout that cannot carry them. The .NET 8 PDF profile remains unqualified because native publishing fails in the Apple linker. Other architectures and the complete API surface are outside this profile.'
    }
)
$iworkPdfHostPath = Join-Path $RepositoryRoot 'Sources\OfficeIMO.Workflows.IWork.AotSmoke\OfficeIMO.Workflows.IWork.AotSmoke.csproj'
[xml] $iworkPdfHost = Get-Content -LiteralPath $iworkPdfHostPath -Raw
$iworkPdfReferences = @($iworkPdfHost.SelectNodes('/Project/ItemGroup/ProjectReference') |
    ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension(([string] $_.Include).Replace('\', '/')) })
if ($iworkPdfReferences.Count -ne 1 -or $iworkPdfReferences[0] -ne 'OfficeIMO.Workflows.IWork' -or
    [string] $iworkPdfHost.Project.PropertyGroup.PublishAot -ne 'true') {
    throw 'The bounded iWork PDF NativeAOT host must reference the workflow owner and enable native publishing.'
}
$nativeDrivers = @(
    [ordered]@{
        name = 'OfficeIMO.Odbc'
        evidence = 'The optional Windows x64 shared library publishes with NativeAOT and executes through Windows ODBC manager and an independent System.Data.Odbc client in the Excel ODBC contracts workflow.'
    }
)
$nonNativeValidated = @(
    [ordered]@{
        name = 'OfficeIMO.Comic'
        classification = 'managed-cross-platform'
        evidence = 'The reader and its conversion routes are exercised by managed .NET 8 and 10 contracts. Full-assembly NativeAOT qualification remains open.'
    }
    [ordered]@{
        name = 'OfficeIMO.Fb2'
        classification = 'managed-cross-platform'
        evidence = 'The reader and its conversion routes are exercised by managed .NET 8 and 10 contracts. Full-assembly NativeAOT qualification remains open.'
    }
    [ordered]@{
        name = 'OfficeIMO.Mobi'
        classification = 'managed-cross-platform'
        evidence = 'The reader and its conversion routes are exercised by managed .NET 8 and 10 contracts. Full-assembly NativeAOT qualification remains open.'
    }
    [ordered]@{
        name = 'OfficeIMO.Reader.Access'
        classification = 'managed-cross-platform'
        evidence = 'Packed .NET 10 and .NET Framework 4.7.2 consumers read selected Access rows and round-trip the Reader transport. The adapter has no dedicated NativeAOT qualification.'
    }
    [ordered]@{
        name = 'OfficeIMO.Reader.DocumentExtraction'
        classification = 'managed-cross-platform'
        evidence = 'The provider for the preview Microsoft.Extensions.DocumentExtraction abstraction is exercised by managed .NET 8 and 10 contracts over real Office, PDF, HTML and EPUB documents. NativeAOT qualification waits for the experimental upstream APIs to stabilize.'
    }
    [ordered]@{
        name = 'OfficeIMO.Pdf.Testing'
        classification = 'managed-cross-platform'
        evidence = 'The PDF snapshot assertions run inside test hosts; packed xUnit, NUnit and MSTest consumers on .NET 8 and 10 validate them. Test projects are not published as NativeAOT applications.'
    }
    [ordered]@{
        name = 'PSWriteOffice'
        classification = 'managed-cross-platform'
        evidence = 'The compiled PowerShell module is qualified through packaged PowerShell 7 and Windows PowerShell 5.1 contracts. It runs inside the managed PowerShell host and does not claim NativeAOT support.'
    }
    [ordered]@{
        name = 'OfficeIMO.Access'
        classification = 'managed-cross-platform'
        evidence = 'Managed tests and independent Access and DAO checks cover native MDB and ACCDB reading, inert application inspection, preservation and qualified Jet 4 and ACE 12 creation, editing and conversion. No dedicated NativeAOT qualification host is claimed.'
    }
    [ordered]@{
        name = 'OfficeIMO.ChartForgeX.Markdown'
        classification = 'managed-cross-platform'
        evidence = 'Static Mermaid Word/PDF/HTML/PowerPoint integration, packed .NET 8 and 10 consumers and .NET Framework 4.7.2 cross-compilation are validated; complete adapter NativeAOT qualification is separate.'
    }
    [ordered]@{
        name = 'OfficeIMO.Jupyter.PowerShell'
        classification = 'managed-cross-platform'
        evidence = 'Explicit execution uses a managed host and an installed PowerShell process. Runtime coverage is provided by managed notebook and packaged PowerShell contracts.'
    }
    foreach ($name in @(
        'OfficeIMO.Jupyter'
        'OfficeIMO.Jupyter.Html'
        'OfficeIMO.Jupyter.Import'
        'OfficeIMO.Jupyter.Markdown'
        'OfficeIMO.Jupyter.Pdf'
        'OfficeIMO.Jupyter.Excel'
        'OfficeIMO.Jupyter.Word'
    )) {
        [ordered]@{
            name = $name
            classification = 'managed-cross-platform'
            evidence = 'Notebook document, import and export contracts are qualified by managed .NET 8 and 10 tests and .NET Framework 4.7.2 cross-compilation. Full-assembly NativeAOT qualification remains open.'
        }
    }
    [ordered]@{
        name = 'OfficeIMO.JavaScript.Assets'
        classification = 'managed-cross-platform'
        evidence = 'Embedded JavaScript assets and content hashes are qualified by managed tests and packed .NET 8 and 10 consumers; no NativeAOT host is claimed.'
    }
    [ordered]@{
        name = 'OfficeIMO.Invoicing.KSeF'
        classification = 'managed-cross-platform'
        evidence = 'KSeF transport, cryptography and receipt contracts are qualified through managed .NET 8 and 10 tests; no dedicated NativeAOT qualification host is claimed.'
    }
    [ordered]@{
        name = 'OfficeIMO.AI'
        classification = 'managed-cross-platform'
        evidence = 'The document AI engine targets managed .NET 10 and is validated by its engine contract suite; it has no NativeAOT qualification host.'
    }
    [ordered]@{
        name = 'OfficeIMO.AI.IntelligenceX'
        classification = 'managed-cross-platform'
        evidence = 'The optional IntelligenceX transport adapter targets managed .NET 10; the SDK dependency is not qualified by the repository NativeAOT hosts.'
    }
    [ordered]@{
        name = 'OfficeIMO.AI.Example'
        classification = 'managed-cross-platform'
        evidence = 'The document assistant example is a managed .NET 10 executable and is not distributed as a NativeAOT application.'
    }
    [ordered]@{
        name = 'OfficeIMO.Html.Pdf.Browser'
        classification = 'managed-cross-platform'
        evidence = 'The optional Chromium bridge builds and executes as managed code on supported operating systems; its HtmlTinkerX and Playwright browser runtime is not advertised as NativeAOT-compatible.'
    }
    [ordered]@{
        name = 'OfficeIMO.Html.Pdf.Workbench'
        classification = 'managed-cross-platform'
        evidence = 'The local ASP.NET Core workbench is validated as a managed browser-hosted tool and is not distributed or advertised as NativeAOT-compatible.'
    }
    [ordered]@{
        name = 'OfficeIMO.Studio.Core'
        classification = 'managed-cross-platform'
        evidence = 'The UI-independent Studio core targets managed .NET 10 and passes trim and AOT analyzers; its reachable surface is compiled into the native Studio engine library rather than rooted as a whole.'
    }
    [ordered]@{
        name = 'OfficeIMO.Studio'
        classification = 'managed-cross-platform'
        evidence = 'The Avalonia desktop application is distributed through managed cross-platform publish profiles and is not advertised as NativeAOT-compatible.'
    }
    [ordered]@{
        name = 'OfficeIMO.MarkdownRenderer.Wpf'
        classification = 'managed-windows'
        evidence = 'WPF executable publishing rejects trimming with NETSDK1168; validate this UI package with the managed Windows test lane.'
    }
)
$buildAnalyzers = @(
    [ordered]@{
        name = 'OfficeIMO.Data.Generators'
        evidence = 'The analyzer generates an explicit row-mapping plan that compiles into and executes from the main NativeAOT host; the analyzer itself is a build-time component, not a runtime assembly.'
    }
    [ordered]@{
        name = 'OfficeIMO.Toml.SourceGeneration'
        evidence = 'The generator emits TomlSerializer metadata that compiles into and executes from the OfficeIMO.Toml.AotSmoke NativeAOT host; the generator itself is a build-time component, not a runtime assembly.'
    }
    [ordered]@{
        name = 'OfficeIMO.Yaml.SourceGeneration'
        evidence = 'The generator emits YamlSerializer metadata that compiles into and executes from the OfficeIMO.Yaml.AotSmoke NativeAOT host; the generator itself is a build-time component, not a runtime assembly.'
    }
)

if ($securityRootedLibraries.Count -ne 1 -or $securityRootedLibraries[0] -ne 'OfficeIMO.Security') {
    throw "The optional security NativeAOT host must root exactly OfficeIMO.Security; found $($securityRootedLibraries -join ', ')."
}
if ($c2paRootedLibraries.Count -ne 1 -or $c2paRootedLibraries[0] -ne 'OfficeIMO.Provenance.C2pa') {
    throw "The optional C2PA NativeAOT host must root exactly OfficeIMO.Provenance.C2pa; found $($c2paRootedLibraries -join ', ')."
}
if ($boundedLibraries.Count -ne 1 -or $boundedLibraries[0] -ne 'OfficeIMO.GoogleWorkspace.Auth.GoogleApis') {
    throw "The bounded NativeAOT library set changed: $($boundedLibraries -join ', ')."
}

$catalog = Get-Content -LiteralPath $CatalogPath -Raw | ConvertFrom-Json
$productionNames = @($catalog.components.name | Sort-Object -Unique)
$classifiedNames = @(
    $fullyRootedLibraries
    $boundedLibraries
    $nativeTools.name
    $nativeLibraries.name
    $nativeWorkflowProfiles.name
    $nativeDrivers.name
    $nonNativeValidated.name
    $buildAnalyzers.name
) | Sort-Object -Unique

$missing = @(Compare-Object -ReferenceObject $productionNames -DifferenceObject $classifiedNames |
    Where-Object SideIndicator -EQ '<=' |
    ForEach-Object InputObject)
$unexpected = @(Compare-Object -ReferenceObject $productionNames -DifferenceObject $classifiedNames |
    Where-Object SideIndicator -EQ '=>' |
    ForEach-Object InputObject)
if ($missing.Count -gt 0 -or $unexpected.Count -gt 0) {
    throw "NativeAOT coverage does not match the production catalog. Missing: $($missing -join ', '); unexpected: $($unexpected -join ', ')."
}

$components = foreach ($component in @($catalog.components | Sort-Object name)) {
    $name = [string] $component.name
    if ($name -in $rootedLibraries) {
        $classification = 'native-full-surface'
        $nativeValidated = $true
        $evidence = 'The complete assembly is rooted in the cross-platform NativeAOT host, compiled into native code, and the host starts successfully.'
    } elseif ($name -in $securityRootedLibraries) {
        $classification = 'native-full-surface'
        $nativeValidated = $true
        $evidence = 'The optional security provider is rooted in its dedicated NativeAOT host, then executes CMS and XML DSig signing and verification without changing the ordinary format-consumer graph.'
    } elseif ($name -in $c2paRootedLibraries) {
        $classification = 'native-full-surface'
        $nativeValidated = $true
        $evidence = 'The optional C2PA process adapter is rooted in its dedicated NativeAOT host and exercises the provider-unavailable boundary without adding it to the ordinary format or security dependency graph.'
    } elseif ($name -eq 'OfficeIMO.GoogleWorkspace.Auth.GoogleApis') {
        $classification = 'native-bounded-workflow'
        $nativeValidated = $true
        $evidence = 'The token-store adapter round-trips from the native host. Google authorization APIs remain subject to Google.Apis and Newtonsoft.Json trimming warnings when the entire dependency is rooted.'
    } elseif ($name -in $nativeLibraries.name) {
        $classification = 'native-library'
        $nativeValidated = $true
        $evidence = [string] ($nativeLibraries | Where-Object name -EQ $name).evidence
    } elseif ($name -in $nativeWorkflowProfiles.name) {
        $classification = 'native-bounded-workflow'
        $nativeValidated = $true
        $evidence = [string] ($nativeWorkflowProfiles | Where-Object name -EQ $name).evidence
    } elseif ($name -in $nativeTools.name) {
        $classification = 'native-executable'
        $nativeValidated = $true
        $evidence = [string] ($nativeTools | Where-Object name -EQ $name).evidence
    } elseif ($name -in $nativeDrivers.name) {
        $classification = 'native-windows-driver'
        $nativeValidated = $true
        $evidence = [string] ($nativeDrivers | Where-Object name -EQ $name).evidence
    } elseif ($name -in $buildAnalyzers.name) {
        $classification = 'native-build-analyzer'
        $nativeValidated = $true
        $evidence = [string] ($buildAnalyzers | Where-Object name -EQ $name).evidence
    } elseif ($name -in $nonNativeValidated.name) {
        $nonNativeEntry = @($nonNativeValidated | Where-Object name -EQ $name)[0]
        $classification = [string] $nonNativeEntry.classification
        $nativeValidated = $false
        $evidence = [string] $nonNativeEntry.evidence
    } else {
        throw "Production project '$name' has no NativeAOT classification."
    }

    [ordered]@{
        name = $name
        category = [string] $component.category
        classification = $classification
        nativeAotValidated = $nativeValidated
        evidence = $evidence
    }
}

$matrix = [ordered]@{
    schemaVersion = 1
    format = 'officeimo.nativeaot-project-matrix'
    summary = [ordered]@{
        productionProjectCount = $productionNames.Count
        nativeAotValidatedProjectCount = @($components | Where-Object nativeAotValidated).Count
        fullyRootedLibraryCount = $fullyRootedLibraries.Count
        boundedWorkflowLibraryCount = $boundedLibraries.Count + $nativeWorkflowProfiles.Count
        nativeExecutableCount = $nativeTools.Count
        nativeLibraryCount = $nativeLibraries.Count
        nativeWindowsDriverCount = $nativeDrivers.Count
        nativeBuildAnalyzerCount = $buildAnalyzers.Count
        managedCrossPlatformProjectCount = @($nonNativeValidated | Where-Object classification -EQ 'managed-cross-platform').Count
        managedWindowsProjectCount = @($nonNativeValidated | Where-Object classification -EQ 'managed-windows').Count
    }
    definitions = [ordered]@{
        nativeFullSurface = 'The production library is retained as a complete assembly in the NativeAOT compile graph.'
        nativeBoundedWorkflow = 'A specified workflow publishes and runs natively on its recorded targets; the complete library, dependency and platform surface is not claimed.'
        nativeExecutable = 'The production CLI publishes as a native executable and starts successfully.'
        nativeLibrary = 'The library publishes as a NativeAOT shared library and a native host completes its journey through the exported C interface.'
        nativeWindowsDriver = 'The Windows x64 shared library publishes with NativeAOT and executes through the operating system driver manager.'
        nativeBuildAnalyzer = 'The build-time analyzer emits code that compiles into and executes from a NativeAOT consumer; the analyzer is not deployed as a runtime assembly.'
        managedCrossPlatform = 'The package is validated in its supported cross-platform managed deployment model rather than advertised for NativeAOT.'
        managedWindows = 'The package is validated in its supported managed Windows deployment model rather than advertised for NativeAOT.'
    }
    components = @($components)
}

if (-not [string]::IsNullOrWhiteSpace($JsonOutputPath)) {
    $resolvedOutputPath = [System.IO.Path]::GetFullPath($JsonOutputPath)
    New-Item -ItemType Directory -Path (Split-Path -Parent $resolvedOutputPath) -Force | Out-Null
    $json = ($matrix | ConvertTo-Json -Depth 8).Replace("`r`n", "`n") + "`n"
    [System.IO.File]::WriteAllText($resolvedOutputPath, $json, [System.Text.UTF8Encoding]::new($false))
}

[pscustomobject]@{
    ProductionProjectCount = $matrix.summary.productionProjectCount
    NativeAotValidatedProjectCount = $matrix.summary.nativeAotValidatedProjectCount
    FullyRootedLibraryCount = $matrix.summary.fullyRootedLibraryCount
    BoundedWorkflowLibraryCount = $matrix.summary.boundedWorkflowLibraryCount
    NativeExecutableCount = $matrix.summary.nativeExecutableCount
    NativeLibraryCount = $matrix.summary.nativeLibraryCount
    NativeWindowsDriverCount = $matrix.summary.nativeWindowsDriverCount
    NativeBuildAnalyzerCount = $matrix.summary.nativeBuildAnalyzerCount
    ManagedCrossPlatformProjectCount = $matrix.summary.managedCrossPlatformProjectCount
    ManagedWindowsProjectCount = $matrix.summary.managedWindowsProjectCount
    Status = 'passed'
}
