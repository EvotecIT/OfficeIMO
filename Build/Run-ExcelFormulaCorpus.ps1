<#
.SYNOPSIS
Measures how often recalculating real workbooks gives the results Excel saved in them.
.DESCRIPTION
Fetches pinned public workbooks, recalculates each one in its own worker process and compares every formula result with
the saved one. Each corpus gets its own report: government documents and other projects' test files are not one sample.
#>
[CmdletBinding()]
param(
    # Where the fetched corpora and the reports go. It must be outside the repository: the workbooks are never committed.
    [Parameter(Mandatory)]
    [string] $OutputDirectory,

    # Corpora to measure; all of them when omitted. The first two are real documents, the others test files.
    [ValidateSet('govdocs1-xls', 'govdocs1-xlsx', 'apache-poi', 'libreoffice', 'closedxml', 'exceldatareader', 'calamine', 'openxml-sdk')]
    [string[]] $Corpus = @('govdocs1-xls', 'govdocs1-xlsx', 'apache-poi', 'libreoffice', 'closedxml', 'exceldatareader', 'calamine', 'openxml-sdk'),

    # 'onedocument' restores and measures the published RecursiveAI.OneDocument.Spreadsheets package on the same workbooks.
    [ValidateSet('officeimo', 'onedocument')]
    [string[]] $Engine = @('officeimo'),

    [ValidateRange(1, 16)]
    [int] $Parallelism = 4,

    # Wall-clock limit for one workbook. On a busy machine a low limit reports slow workbooks as timed out.
    [ValidateRange(1, 900)]
    [int] $TimeoutSeconds = 300,

    # Heap limit for each worker process, so one large file cannot exhaust the machine.
    [ValidateRange(256, 65536)]
    [int] $WorkerHeapLimitMB = 6144,

    # Reuse corpora already fetched into the output directory instead of fetching and verifying them again.
    [switch] $SkipFetch,

    # Add file names, formulas and values of a few failures per cause to the JSON report. They are cell contents.
    [switch] $WithDifferenceText
)

$ErrorActionPreference = 'Stop'
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$project = Join-Path $repositoryRoot 'Build/RealWorldCorpus/OfficeIMO.RealWorldCorpus.Tool.csproj'
$manifest = Join-Path $repositoryRoot 'Build/RealWorldCorpus/excel-formula-corpus-sources.json'
. (Join-Path $PSScriptRoot 'RealWorldCorpus/Resolve-CorpusOutput.ps1')
$output = Resolve-CorpusOutput $OutputDirectory $repositoryRoot

$govdocsRoot = 'https://downloads.digitalcorpora.org/corpora/files/govdocs1'
$archives = @{
    'govdocs1-xls' = @(
        @{ Name = '000'; Uri = "$govdocsRoot/zipfiles/000.zip"; Sha256 = '7fb4673ac1905a3ed16a9c5780a70c729c3abc575b06c155b7042b91fa5946aa' }
        @{ Name = '001'; Uri = "$govdocsRoot/zipfiles/001.zip"; Sha256 = 'bb3d9c7a68c00b5da108a5614efd2922b53604a6824324f6ab392282d786e384' }
        @{ Name = '002'; Uri = "$govdocsRoot/zipfiles/002.zip"; Sha256 = 'ebfa5ad237ef8271b92ba043470003ea63464b80f481c1b87e8cc27dfc63de91' }
        @{ Name = '003'; Uri = "$govdocsRoot/zipfiles/003.zip"; Sha256 = 'd51fa1f5a9182639211609e16dd746d36dec9268068cdf277f0741914456bddb' }
        @{ Name = '004'; Uri = "$govdocsRoot/zipfiles/004.zip"; Sha256 = 'a9a217af7e8069ccb5f4f9df4ee97fb4479e4e880602bdfc91a8003065302a23' }
    )
    'govdocs1-xlsx' = @(
        @{ Name = 'xlsx'; Uri = "$govdocsRoot/by_type/xlsx.zip"; Sha256 = '058ddd92e78d7c00d9b3ca624ad88b72b5e5a773e08dfbfcb467ccac00fe31da' }
    )
}

# Takes only the workbooks out of an archive, under names made here, so no path from the archive reaches the disk.
function Expand-Workbooks([string] $Archive, [string] $Destination) {
    [void] (New-Item -ItemType Directory -Path $Destination -Force)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Archive)
    try {
        foreach ($entry in $zip.Entries) {
            if ([System.IO.Path]::GetExtension($entry.Name) -notin '.xls', '.xlsx', '.xlsm') { continue }
            if ($entry.Name -notmatch '^[0-9]+\.[a-z]+$' -or $entry.Length -gt 1GB) { throw "Unexpected entry in $Archive." }
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $Destination $entry.Name), $true)
        }
    } finally { $zip.Dispose() }
}

$build = @('--framework', 'net10.0', '--configuration', 'Release')
$comparison = if ($Engine -contains 'onedocument') { @('-p:OneDocumentComparison=true') } else { @() }
& dotnet build $project @build @comparison --nologo --verbosity quiet
if ($LASTEXITCODE -ne 0) { throw "The corpus runner did not build (exit code $LASTEXITCODE)." }

$projects = Join-Path $output 'corpus/projects'
$selectedProjects = @($Corpus | Where-Object { -not $archives.ContainsKey($_) })
if (-not $SkipFetch) {
    foreach ($id in $Corpus | Where-Object { $archives.ContainsKey($_) }) {
        $destination = Join-Path $output "corpus/$id"
        if (Test-Path -LiteralPath $destination) { Remove-Item -LiteralPath $destination -Recurse -Force }
        [void] (New-Item -ItemType Directory -Path $destination -Force)
        foreach ($archive in $archives[$id]) {
            $file = Join-Path $output "corpus/$id-$($archive.Name).zip"
            try {
                Invoke-WebRequest -Uri $archive.Uri -OutFile $file
                $actual = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
                if ($actual -ne $archive.Sha256) { throw "$($archive.Uri) has SHA-256 $actual instead of $($archive.Sha256)." }
                Expand-Workbooks $file (Join-Path $destination $archive.Name)
            } finally { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
        }
    }
    if ($selectedProjects) {
        & dotnet run --project $project @build --no-build -- fetch-sources --manifest $manifest --output $projects --sources ($selectedProjects -join ',')
        if ($LASTEXITCODE -ne 0) { throw "The test files could not be fetched and verified (exit code $LASTEXITCODE)." }
    }
}

foreach ($name in $Engine) {
    foreach ($id in $Corpus) {
        $inputDirectory = if ($archives.ContainsKey($id)) { Join-Path $output "corpus/$id" } else { Join-Path $projects "files/$id" }
        $report = Join-Path $output "reports/$id.$name"
        Write-Host "== $id, $name"
        $run = @(
            'run', '--operation', 'excel-formulas', '--formula-engine', $name,
            '--input', $inputDirectory, '--json', "$report.json", '--markdown', "$report.md", '--corpus-id', $id,
            '--max-per-format', '5000', '--max-total', '5000', '--max-traversal-entries', '20000',
            '--timeout-seconds', $TimeoutSeconds, '--parallelism', $Parallelism, '--worker-heap-limit-mb', $WorkerHeapLimitMB
        )
        if ($WithDifferenceText) { $run += @('--include-difference-text', '--include-source-names') }
        & dotnet run --project $project @build --no-build -- @run
        if ($LASTEXITCODE -ne 0) { throw "The $id run failed (exit code $LASTEXITCODE)." }
    }
}
