[CmdletBinding()]
param(
    [string] $ManifestPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Rtf.Tests\Documents\RtfCorpus\corpus-manifest.json'),
    [string] $Configuration = 'Debug',
    [string] $Framework = 'net10.0',
    [switch] $NoRestore,
    [switch] $NoBuild
)

$ErrorActionPreference = 'Stop'
$project = Join-Path $PSScriptRoot 'ProducerCorpus/ExternalEvidenceVerifier/ExternalEvidenceVerifier.csproj'
$arguments = @('run', '--project', $project, '--configuration', $Configuration, '--framework', $Framework)
if ($NoRestore) { $arguments += '--no-restore' }
if ($NoBuild) { $arguments += '--no-build' }
$manifest = (Resolve-Path -LiteralPath $ManifestPath).Path
$downloads = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-evidence-' + [guid]::NewGuid().ToString('N'))
try {
    foreach ($artifact in (Get-Content -LiteralPath $manifest -Raw -Encoding UTF8 | ConvertFrom-Json).externalArtifacts) {
        & (Join-Path $PSScriptRoot 'Ci/Save-CheckDownload.ps1') -Uri $artifact.sourceUrl -DestinationPath (Join-Path $downloads $artifact.id) `
            -MaximumBytes $artifact.bytes -Sha256 $artifact.sha256
    }
    $arguments += @('--', 'rtf', $manifest, $downloads)
    & dotnet @arguments
    if ($LASTEXITCODE -ne 0) { throw 'External RTF producer evidence failed.' }
} finally {
    Remove-Item -LiteralPath $downloads -Recurse -Force -ErrorAction SilentlyContinue
}
