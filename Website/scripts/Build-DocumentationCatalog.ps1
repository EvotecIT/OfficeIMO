param(
    [string] $RepositoryRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path,
    [string] $SiteRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path,
    [string] $OutputPath = ''
)

$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $SiteRoot 'data\documentation_catalog.json'
}

function Get-ProjectValue {
    param([xml] $Project, [string] $Name)

    $values = @(@($Project.Project.PropertyGroup.$Name) |
        ForEach-Object { [string] $_ } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($values.Count -gt 0) { return $values[-1].Trim() }
    return ''
}

function Get-TargetFrameworks {
    param([xml] $Project)

    # Union of every TargetFramework(s) value, so a Windows-only net472 added under a condition is listed too.
    $frameworks = [System.Collections.Generic.List[string]]::new()
    foreach ($name in 'TargetFrameworks', 'TargetFramework') {
        foreach ($value in @($Project.Project.PropertyGroup.$name)) {
            $text = if ($value -is [System.Xml.XmlElement]) { $value.InnerText } else { [string] $value }
            foreach ($framework in $text.Split(';')) {
                $framework = $framework.Trim()
                if ($framework -and $framework -notlike '*$(*' -and -not $frameworks.Contains($framework)) { $frameworks.Add($framework) }
            }
        }
    }
    return @($frameworks)
}

function Get-ComponentCategory {
    param([string] $Name)

    switch -Regex ($Name) {
        '^PSWriteOffice$' { return 'PowerShell automation' }
        '^OfficeIMO\.Reader' { return 'Extraction and ingestion' }
        '^OfficeIMO\.(Word|Excel|PowerPoint)' { return 'Office documents' }
        '^OfficeIMO\.MarkdownRenderer' { return 'Rendering surfaces' }
        '^OfficeIMO\.(Pdf|Html|Markdown|Rtf|AsciiDoc|Latex|Invoicing)' { return 'Publishing and conversion' }
        '^OfficeIMO\.(Email|OneNote|OpenDocument|Epub|CSV|Json|Yaml|Visio|IWork|Chm|DjVu|Publisher|Access|Project|Xps|Mhtml|Toml|Opml|DocBook|Bibliography|Browser|Comic|Fb2|Mobi)' { return 'Formats and interoperability' }
        '^OfficeIMO\.GoogleWorkspace|Google(Docs|Sheets|Slides)$' { return 'Google Workspace' }
        '^OfficeIMO\.(Archives|Drawing|Ocr|Provenance|Security|Zip|Markup|Adf|Confluence)' { return 'Foundations and integrations' }
        default { return 'Specialized components' }
    }
}

function Get-DocumentationUrl {
    param([string] $Name)

    switch -Regex ($Name) {
        '^PSWriteOffice$' { return '/docs/pswriteoffice/' }
        '^OfficeIMO\.Notebook\.PowerShell$' { return 'https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Jupyter.PowerShell/README.md' }
        '^OfficeIMO\.Tool$' { return '/docs/cli/' }
        '^OfficeIMO\.(?:IWork|Reader\.IWork|Word\.IWork|Excel\.IWork|PowerPoint\.IWork)$' { return '/docs/iwork/' }
        '^OfficeIMO\.Word' { return '/docs/word/' }
        '^OfficeIMO\.Excel' { return '/docs/excel/' }
        '^OfficeIMO\.PowerPoint' { return '/docs/powerpoint/' }
        '^OfficeIMO\.Pdf' { return '/docs/pdf/' }
        '^OfficeIMO\.Email' { return '/docs/email/' }
        '^OfficeIMO\.OneNote' { return '/docs/onenote/' }
        '^OfficeIMO\.Html' { return '/docs/html/' }
        '^OfficeIMO\.Mhtml' { return '/docs/html/' }
        '^OfficeIMO\.OpenDocument' { return '/docs/open-document/' }
        '^OfficeIMO\.Markdown' { return '/docs/markdown/' }
        '^OfficeIMO\.Rtf' { return '/docs/rtf/' }
        '^OfficeIMO\.Epub' { return '/docs/epub/' }
        '^OfficeIMO\.Comic$' { return 'https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Comic/README.md' }
        '^OfficeIMO\.Fb2$' { return 'https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Fb2/README.md' }
        '^OfficeIMO\.Mobi$' { return 'https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Mobi/README.md' }
        '^OfficeIMO\.Data\.Conversions' { return '/docs/data-conversions/' }
        '^OfficeIMO\.CSV' { return '/docs/csv/' }
        '^OfficeIMO\.Yaml' { return '/docs/yaml/' }
        '^OfficeIMO\.Visio' { return '/docs/visio/' }
        '^OfficeIMO\.Project' { return '/docs/project/' }
        '^OfficeIMO\.Reporting' { return '/docs/reporting/' }
        '^OfficeIMO\.Access' { return '/docs/access/' }
        '^OfficeIMO\.Publisher' { return '/docs/publisher/' }
        '^OfficeIMO\.Xps' { return '/docs/xps/' }
        '^OfficeIMO\.Printing' { return '/docs/tasks/print-documents/' }
        '^OfficeIMO\.Invoicing' { return '/docs/invoicing/' }
        '^OfficeIMO\.Archives' { return '/docs/archives/' }
        '^OfficeIMO\.Security' { return '/docs/security/' }
        '^OfficeIMO\.Toml' { return '/docs/toml/' }
        '^OfficeIMO\.(?:AsciiDoc|Latex|DocBook|Chm|Opml|DjVu|Confluence|Adf|Markup|Bibliography)' { return '/docs/text-formats/' }
        '^OfficeIMO\.(?:ChartForgeX|Ocr|Provenance)' { return '/docs/foundations/' }
        '^OfficeIMO\.Reader' { return '/docs/reader/' }
        '^OfficeIMO\.GoogleWorkspace|Google(Docs|Sheets|Slides)$' { return '/docs/google-workspace/' }
        default { return '/docs/capabilities/packages/' }
    }
}

$inventory = & (Join-Path $PSScriptRoot 'Get-DocumentationProjectInventory.ps1') -RepositoryRoot $RepositoryRoot
$allProjects = @($inventory.All)
$testProjects = @($inventory.Tests)
$benchmarkProjects = @($inventory.Benchmarks)
$validationProjects = @($inventory.Validation)
$productionProjects = @($inventory.Production)

$referenceCounts = @{}
foreach ($testProject in $testProjects) {
    [xml] $testXml = Get-Content -LiteralPath $testProject.FullName -Raw
    foreach ($reference in @($testXml.Project.ItemGroup.ProjectReference)) {
        $include = [string] $reference.Include
        if ([string]::IsNullOrWhiteSpace($include)) { continue }
        $referencedPath = [System.IO.Path]::GetFullPath((Join-Path $testProject.DirectoryName $include))
        if (-not $referenceCounts.ContainsKey($referencedPath)) { $referenceCounts[$referencedPath] = 0 }
        $referenceCounts[$referencedPath]++
    }
}

$pipelinePath = Join-Path $SiteRoot 'pipeline.json'
$pipeline = Get-Content -LiteralPath $pipelinePath -Raw | ConvertFrom-Json
$apiRoutes = @{}
foreach ($step in @($pipeline.steps | Where-Object task -EQ 'apidocs' | ForEach-Object { if ($_.inputs) { $_.inputs } else { $_ } })) {
    $assemblyName = [System.IO.Path]::GetFileNameWithoutExtension([string] $step.assembly)
    if (-not [string]::IsNullOrWhiteSpace($assemblyName)) {
        $apiRoutes[$assemblyName] = ([string] $step.baseUrl).TrimEnd('/') + '/'
    }
}

$components = foreach ($projectFile in ($productionProjects | Sort-Object BaseName)) {
    [xml] $project = Get-Content -LiteralPath $projectFile.FullName -Raw
    $name = $projectFile.BaseName
    $packageId = Get-ProjectValue -Project $project -Name 'PackageId'
    if ([string]::IsNullOrWhiteSpace($packageId)) { $packageId = $name }
    $description = Get-ProjectValue -Project $project -Name 'Description'
    if ([string]::IsNullOrWhiteSpace($description)) {
        $description = "$name is a focused component in the OfficeIMO managed document platform."
    }
    $isPackable = (Get-ProjectValue -Project $project -Name 'IsPackable') -ne 'false'
    $outputType = Get-ProjectValue -Project $project -Name 'OutputType'
    $projectPath = [System.IO.Path]::GetRelativePath($RepositoryRoot, $projectFile.FullName).Replace('\', '/')
    $sourceCount = @(Get-ChildItem -LiteralPath $projectFile.DirectoryName -Recurse -File -Filter '*.cs' |
        Where-Object {
            $relativeSourcePath = [System.IO.Path]::GetRelativePath($projectFile.DirectoryName, $_.FullName).Replace('\', '/')
            $relativeSourcePath -notmatch '(^|/)(?:bin|obj)(?:/|$)'
        }).Count
    $resolvedProjectPath = [System.IO.Path]::GetFullPath($projectFile.FullName)

    [ordered]@{
        name = $name
        packageId = $packageId
        category = Get-ComponentCategory -Name $name
        description = $description
        kind = if ($outputType -eq 'Exe') { 'tool' } elseif ($isPackable) { 'package' } else { 'library' }
        projectPath = $projectPath
        sourceFileCount = $sourceCount
        referencingTestProjectCount = if ($referenceCounts.ContainsKey($resolvedProjectPath)) { $referenceCounts[$resolvedProjectPath] } else { 0 }
        docsUrl = Get-DocumentationUrl -Name $name
        apiUrl = if ($apiRoutes.ContainsKey((Get-ProjectValue -Project $project -Name 'AssemblyName'))) { $apiRoutes[(Get-ProjectValue -Project $project -Name 'AssemblyName')] } elseif ($apiRoutes.ContainsKey($name)) { $apiRoutes[$name] } else { $null }
        packageUrl = if ($isPackable) { "https://www.nuget.org/packages/$packageId" } else { $null }
        targetFrameworks = @(Get-TargetFrameworks -Project $project)
    }
}

$componentIndexesByName = @{}
for ($componentIndex = 0; $componentIndex -lt $components.Count; $componentIndex++) {
    $componentIndexesByName[[string] $components[$componentIndex]['name']] = $componentIndex
}
$categories = @($components | Group-Object { $_['category'] } | Sort-Object Name | ForEach-Object {
    [ordered]@{
        name = $_.Name
        componentCount = $_.Count
        componentIndexes = @($_.Group | ForEach-Object { $componentIndexesByName[[string] $_['name']] })
    }
})
$powerShellApiAvailable = Test-Path -LiteralPath (Join-Path $SiteRoot 'data\apidocs\powershell\command-metadata.json') -PathType Leaf
$powerShellCatalogPath = Join-Path $SiteRoot 'data\pswriteoffice_command_catalog.json'
$powerShellCatalog = if (Test-Path -LiteralPath $powerShellCatalogPath -PathType Leaf) {
    Get-Content -LiteralPath $powerShellCatalogPath -Raw | ConvertFrom-Json
} else {
    $null
}
$apiReferenceCount = $apiRoutes.Count + $(if ($powerShellApiAvailable) { 1 } else { 0 })

$capabilitiesRoot = Join-Path $SiteRoot 'content\docs\capabilities'
$packagesRoot = Join-Path $capabilitiesRoot 'packages'
New-Item -ItemType Directory -Path $packagesRoot -Force | Out-Null

$overview = [System.Text.StringBuilder]::new()
[void] $overview.AppendLine('---')
[void] $overview.AppendLine('title: "OfficeIMO Capability Catalog"')
[void] $overview.AppendLine('description: "Navigate the complete managed document platform by workflow, component family, generated API, and validation evidence. Find examples and API links."')
[void] $overview.AppendLine('layout: docs')
[void] $overview.AppendLine('---')
[void] $overview.AppendLine()
[void] $overview.AppendLine("OfficeIMO is a modular document platform, not a single basic DOCX helper. The repository currently contains **$($components.Count) production libraries, adapters, renderers, and tools**, backed by **$($testProjects.Count) test projects**, **$($benchmarkProjects.Count) benchmark projects**, and dedicated validation applications.")
[void] $overview.AppendLine()
[void] $overview.AppendLine('## Choose the right depth')
[void] $overview.AppendLine()
[void] $overview.AppendLine('| Need | Start here |')
[void] $overview.AppendLine('|---|---|')
[void] $overview.AppendLine('| Build or edit a document | Use the Word, Excel, PowerPoint, PDF, email, OneNote, OpenDocument, Markdown, CSV, or Visio guide. |')
[void] $overview.AppendLine('| Move content between formats | Open the conversion map to choose the source package, destination adapter, and expected loss policy. |')
[void] $overview.AppendLine('| Normalize mixed documents | Start with Reader and add only the format adapters your application needs. |')
$powerShellCatalogDescription = if ($null -ne $powerShellCatalog) {
    "Use PSWriteOffice and its manifest-derived $($powerShellCatalog.module.commandCount)-command catalog."
} else {
    'Use PSWriteOffice and its manifest-derived command catalog.'
}
[void] $overview.AppendLine("| Automate from scripts | $powerShellCatalogDescription |")
[void] $overview.AppendLine('| Inspect exact members | Move from a conceptual guide into one of the generated API references. |')
[void] $overview.AppendLine('| Evaluate deployment constraints | Use the validation and AOT pages for executable evidence and known boundaries. |')
[void] $overview.AppendLine()
[void] $overview.AppendLine('## Component families')
[void] $overview.AppendLine()
foreach ($category in $categories) {
    [void] $overview.AppendLine("- **$($category.name):** $($category.componentCount) focused components")
}
[void] $overview.AppendLine()
[void] $overview.AppendLine('The [complete package and component index](./packages/) is generated from project metadata, so descriptions, source links, API availability, and test-reference counts stay aligned with the repository.')
[void] $overview.AppendLine()
[void] $overview.AppendLine('## Evidence, not blanket promises')
[void] $overview.AppendLine()
[void] $overview.AppendLine('Support is stated at the scenario level. A package can be cross-platform while a renderer, OCR provider, browser runtime, authentication provider, or NativeAOT path has additional constraints. The [validation guide](./validation/) separates source compatibility, automated tests, published artifacts, and executed deployment paths.')
Set-Content -LiteralPath (Join-Path $capabilitiesRoot 'index.md') -Value $overview.ToString() -Encoding utf8 -NoNewline

$packagePage = [System.Text.StringBuilder]::new()
[void] $packagePage.AppendLine('---')
[void] $packagePage.AppendLine('title: "Packages and Components"')
[void] $packagePage.AppendLine('description: "A source-derived index of every production OfficeIMO library, adapter, renderer, and tool. Includes examples and API links."')
[void] $packagePage.AppendLine('layout: docs')
[void] $packagePage.AppendLine('---')
[void] $packagePage.AppendLine()
[void] $packagePage.AppendLine('This page is generated from the repository project files. It includes focused engines, conversion adapters, Reader providers, rendering surfaces, command-line tools, and integration packages that are easy to miss when only the top-level product pages are visible.')
foreach ($categoryName in @($categories.name)) {
    [void] $packagePage.AppendLine()
    [void] $packagePage.AppendLine("## $categoryName")
    [void] $packagePage.AppendLine()
    [void] $packagePage.AppendLine('| Component | What it owns | Evidence and next steps |')
    [void] $packagePage.AppendLine('|---|---|---|')
    foreach ($component in @($components | Where-Object { $_['category'] -eq $categoryName } | Sort-Object { $_['name'] })) {
        $name = [string] $component['name']
        $description = ([string] $component['description']).Replace('|', '\|')
        $links = [System.Collections.Generic.List[string]]::new()
        $componentName = [string] $component['name']
        $links.Add("[$componentName guide]($($component['docsUrl']))")
        if ($component['apiUrl']) { $links.Add("[$componentName API]($($component['apiUrl']))") }
        if ($component['packageUrl']) { $links.Add("[$componentName package]($($component['packageUrl']))") }
        $links.Add("$($component['sourceFileCount']) source files")
        if ([int] $component['referencingTestProjectCount'] -gt 0) {
            $links.Add("$($component['referencingTestProjectCount']) referencing test project(s)")
        }
        [void] $packagePage.AppendLine("| ``$name`` | $description | $($links -join ' · ') |")
    }
}
[void] $packagePage.AppendLine()
[void] $packagePage.AppendLine('Project metadata proves that a component exists and identifies its intended ownership. Use the linked conceptual guide, generated API, examples, and tests to validate the exact scenario you plan to ship.')
Set-Content -LiteralPath (Join-Path $packagesRoot 'index.md') -Value $packagePage.ToString() -Encoding utf8 -NoNewline

$docs = @(Get-ChildItem -LiteralPath (Join-Path $SiteRoot 'content\docs') -Recurse -File -Filter '*.md')
$wordCount = 0
foreach ($doc in $docs) {
    $text = Get-Content -LiteralPath $doc.FullName -Raw
    $wordCount += @([regex]::Matches($text, '\b[\p{L}\p{N}][\p{L}\p{N}\-\.]*\b')).Count
}

$catalog = [ordered]@{
    schemaVersion = 1
    format = 'officeimo.documentation-catalog'
    repository = [ordered]@{
        projectCount = $allProjects.Count
        productionComponentCount = $components.Count
        testProjectCount = $testProjects.Count
        benchmarkProjectCount = $benchmarkProjects.Count
        validationProjectCount = $validationProjects.Count
        apiReferenceCount = $apiReferenceCount
        conceptualPageCount = $docs.Count
        conceptualWordCount = $wordCount
    }
    categories = $categories
    components = @($components)
}

$parent = Split-Path -Parent $OutputPath
New-Item -ItemType Directory -Path $parent -Force | Out-Null
$catalog | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $OutputPath -Encoding utf8

[PSCustomObject]@{
    OutputPath = (Resolve-Path -LiteralPath $OutputPath).Path
    ProjectCount = $allProjects.Count
    ProductionComponentCount = $components.Count
    TestProjectCount = $testProjects.Count
    ApiReferenceCount = $apiReferenceCount
    ConceptualPageCount = $docs.Count
}
