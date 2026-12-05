[CmdletBinding()]
param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '../artifacts/invoicing-standards'),
    [string] $Framework = 'net10.0',
    [string] $JavaExecutable = 'java'
)
$ErrorActionPreference = 'Stop'
$repository = Split-Path $PSScriptRoot -Parent
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
if (!(Test-Path -LiteralPath $OutputPath)) { $null = New-Item -ItemType Directory -Path $OutputPath }
# Read download identities from the owning validator rather than maintaining duplicate pins.
$bundleSource = Get-Content (Join-Path $repository 'Sources/OfficeIMO.Invoicing/Standards/InvoiceRuleBundle.cs') -Raw
$runnerSource = Get-Content (Join-Path $repository 'Sources/OfficeIMO.Invoicing/Standards/SaxonInvoiceRulesRunner.cs') -Raw
function Get-Constant([string] $Source, [string] $Name) {
    $match = [regex]::Match($Source, 'public const string ' + [regex]::Escape($Name) + ' = "([^"]+)";')
    if (!$match.Success) { throw "Missing validator constant: $Name" }
    $match.Groups[1].Value
}
function Get-PinnedArtifact([string] $Url, [string] $Hash, [string] $Name) {
    $target = Join-Path $OutputPath $Name
    if (!(Test-Path -LiteralPath $target)) {
        $download = @{ Uri = $Url; OutFile = $target; TimeoutSec = 120; MaximumRetryCount = 3; RetryIntervalSec = 2 }
        if ($Url -match '^https://github\.com/([^/]+/[^/]+)/releases/download/([^/]+)/[^/]+$') {
            # Keep the validator's canonical URL and select those same pinned bytes through the asset API.
            $releaseUrl = "https://api.github.com/repos/$($Matches[1])/releases/tags/$($Matches[2])"
            $headers = @{ Accept = 'application/vnd.github+json' }
            if ($env:GITHUB_TOKEN) { $headers.Authorization = "Bearer $env:GITHUB_TOKEN" }
            $release = Invoke-RestMethod -Uri $releaseUrl -Headers $headers -TimeoutSec 120 -MaximumRetryCount 3 -RetryIntervalSec 2
            $assets = @($release.assets | Where-Object { $_.browser_download_url -ceq $Url })
            if ($assets.Count -ne 1) { throw "Pinned release asset not found: $Url" }
            $download.Uri = $assets[0].url
            $headers.Accept = 'application/octet-stream'
            $download.Headers = $headers
        }
        Invoke-WebRequest @download
    }
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $Hash) { throw "Artifact hash mismatch: $target" }
    $target
}
$bundle = Get-PinnedArtifact (Get-Constant $bundleSource 'XRechnungDownloadUrl') (Get-Constant $bundleSource 'XRechnungSha256') 'xrechnung.zip'
$peppol = Get-PinnedArtifact (Get-Constant $bundleSource 'PeppolDownloadUrl') (Get-Constant $bundleSource 'PeppolSha256') 'peppol.sch'
$facturX = Get-PinnedArtifact (Get-Constant $bundleSource 'FacturXDownloadUrl') (Get-Constant $bundleSource 'FacturXSha256') 'factur-x.zip'
$saxon = Get-PinnedArtifact (Get-Constant $runnerSource 'DownloadUrl') (Get-Constant $runnerSource 'ArchiveSha256') 'saxon.zip'
$corpusManifest = Get-Content (Join-Path $repository 'Sources/OfficeIMO.Invoicing.Tests/Fixtures/invoice-corpus.json') -Raw | ConvertFrom-Json
$producerArchive = Get-PinnedArtifact $corpusManifest.facturX.archiveUrl $corpusManifest.facturX.archiveSha256 'factur-x-producer.zip'
$producerPath = Join-Path $OutputPath 'factur-x-producer'
if (!(Test-Path -LiteralPath $producerPath)) { Expand-Archive -LiteralPath $producerArchive -DestinationPath $producerPath }
$saxonPath = Join-Path $OutputPath 'saxon'
if (!(Test-Path -LiteralPath $saxonPath)) { Expand-Archive -LiteralPath $saxon -DestinationPath $saxonPath }
$variables = @{
    OFFICEIMO_INVOICE_STANDARDS_TESTS = '1'
    OFFICEIMO_INVOICE_RULE_BUNDLE = $bundle
    OFFICEIMO_INVOICE_PEPPOL_RULES = $peppol
    OFFICEIMO_INVOICE_FACTURX_RULE_BUNDLE = $facturX
    OFFICEIMO_INVOICE_SAXON_JAR = (Join-Path $saxonPath 'saxon-he-12.10.jar')
    OFFICEIMO_INVOICE_JAVA = $JavaExecutable
    OFFICEIMO_INVOICE_FACTURX_PRODUCER_CORPUS = (Join-Path $producerPath $corpusManifest.facturX.fixtureRoot)
    OFFICEIMO_INVOICE_EVIDENCE = (Join-Path $OutputPath 'evidence')
}
$previous = @{}
try {
    foreach ($name in $variables.Keys) {
        $previous[$name] = [Environment]::GetEnvironmentVariable($name, 'Process')
        [Environment]::SetEnvironmentVariable($name, $variables[$name], 'Process')
    }
    dotnet test (Join-Path $repository 'Sources/OfficeIMO.Invoicing.Tests/OfficeIMO.Invoicing.Tests.csproj') -c Release -f $Framework --filter 'FullyQualifiedName~OfficeIMO.Invoicing.Validation.Tests' --logger 'console;verbosity=normal'
    if ($LASTEXITCODE -ne 0) { throw "Invoice standards tests failed ($LASTEXITCODE)." }
    dotnet test (Join-Path $repository 'Sources/OfficeIMO.Invoicing.KSeF.Tests/OfficeIMO.Invoicing.KSeF.Tests.csproj') -c Release -f $Framework --logger 'console;verbosity=normal'
    if ($LASTEXITCODE -ne 0) { throw "KSeF invoice tests failed ($LASTEXITCODE)." }
} finally {
    foreach ($name in $previous.Keys) { [Environment]::SetEnvironmentVariable($name, $previous[$name], 'Process') }
}
