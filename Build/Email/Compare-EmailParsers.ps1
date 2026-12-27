<#
.SYNOPSIS
Reads message collections with OfficeIMO.Email, MimeKit and Python's email package and reports where they differ.
.DESCRIPTION
The MimeKit and MSGReader samples are read from checkouts at the revisions in the producer catalog, below
OFFICEIMO_EMAIL_CORPUS_ROOT or EVOTEC_GITHUB_ROOT. The Enron collection takes part when EnronPath names the archive.
Nothing is downloaded, and no message is unpacked to disk or opened in another program.
The run fails when a difference has no known cause. OutputPath receives differences.jsonl with excerpts of the messages;
keep that file local.
.PARAMETER EnronPath
enron_mail_20150507.tar.gz from https://www.cs.cmu.edu/~enron/.
.PARAMETER Full
Reads every message of the Enron collection instead of every hundredth, which takes several minutes.
.PARAMETER UpdatePage
Writes the results to Docs/officeimo.email-parser-comparison.md.
#>
[CmdletBinding()]
param(
    [string] $EnronPath,
    [string] $OutputPath,
    [string] $ArtifactsPath,
    [string] $Python = 'python',
    [switch] $Full,
    [switch] $UpdatePage
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$repoRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$catalog = Get-Content -Raw (Join-Path $repoRoot 'Sources/OfficeIMO.Email.Tests/Corpora/producer-corpora.json') | ConvertFrom-Json
if (-not $OutputPath) { $OutputPath = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-email-comparison-' + [Guid]::NewGuid().ToString('N')) }
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (-not $ArtifactsPath) { $ArtifactsPath = Join-Path $OutputPath 'build' }
$ArtifactsPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArtifactsPath)

$options = @('compare-parsers', '--script', (Join-Path $PSScriptRoot 'observe_messages.py'), '--python', $Python, '--output', $OutputPath)
foreach ($collection in @(@('mimekit', 'MimeKit'), @('msgreader', 'MSGReader'))) {
    $source = $catalog.sources | Where-Object id -eq $collection[0]
    $root = & "$PSScriptRoot/Test-EmailCorpusRevision.ps1" -Source $source
    $options += '--directory', ($collection[1] + '=' + (Join-Path $root "$($source.repositoryFolder)/$($source.fixtureRoot)"))
}
if ($EnronPath) {
    $EnronPath = (Resolve-Path -LiteralPath $EnronPath).ProviderPath
    $archive = ($catalog.sources | Where-Object id -eq 'enron').fixtures[0]
    if ((Get-FileHash -LiteralPath $EnronPath -Algorithm SHA256).Hash -ne $archive.sha256) { throw 'The Enron archive is not the one in the catalog.' }
    $options += '--enron', $EnronPath, '--enron-step', $(if ($Full) { 1 } else { 100 })
} elseif ($Full) { throw 'Full needs EnronPath.' }
if ($UpdatePage) { $options += '--page', (Join-Path $repoRoot 'Docs/officeimo.email-parser-comparison.md') }

dotnet build (Join-Path $repoRoot 'Sources/OfficeIMO.Email.Benchmarks.Comparisons') -c Release -f net10.0 --artifacts-path $ArtifactsPath -v q --nologo
if ($LASTEXITCODE -ne 0) { throw 'The comparison project did not build.' }
dotnet (Join-Path $ArtifactsPath 'bin/OfficeIMO.Email.Benchmarks.Comparisons/release_net10.0/OfficeIMO.Email.Benchmarks.Comparisons.dll') @options
if ($LASTEXITCODE -ne 0) { throw "The comparison failed. See $OutputPath." }
