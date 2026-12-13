# The test harness resolves the first existing checkout in this same order.
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [PSCustomObject] $Source
)
$ErrorActionPreference = 'Stop'
$repository = $null
foreach ($root in @($env:OFFICEIMO_EMAIL_CORPUS_ROOT, $env:EVOTEC_GITHUB_ROOT)) {
    if ([string]::IsNullOrWhiteSpace($root)) { continue }
    $absoluteRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($root)
    $candidate = Join-Path $absoluteRoot $Source.repositoryFolder
    if ([IO.Directory]::Exists($candidate)) {
        $repository = $candidate
        break
    }
}
if (-not $repository) { throw 'The requested producer checkout is missing.' }
$revision = & git -C $repository rev-parse --verify HEAD 2>$null
if ($LASTEXITCODE -ne 0 -or $revision -ne $Source.revision) {
    throw 'The producer checkout differs from the catalog revision.'
}
# Status alone omits skip-worktree and assume-unchanged entries.
$tracked = @(& git -C $repository -c core.quotePath=false ls-files -v --stage -- $Source.fixtureRoot)
if ($LASTEXITCODE -ne 0 -or $tracked.Count -eq 0 -or ($tracked -cnotmatch '^H ')) {
    throw 'The producer fixture tree is incomplete or has unchecked entries.'
}
$changes = & git -C $repository status --porcelain --untracked-files=all --ignored -- $Source.fixtureRoot
if ($LASTEXITCODE -ne 0 -or $changes) { throw 'The producer fixture tree is not clean.' }
# Clean filters, working-tree-encoding and autocrlf can all change the bytes
# while status remains clean. Compare raw files with the verified index in batches.
for ($offset = 0; $offset -lt $tracked.Count; $offset += 32) {
    $paths = [Collections.Generic.List[string]]::new()
    $expected = [Collections.Generic.List[string]]::new()
    $limit = [Math]::Min($offset + 32, $tracked.Count)
    for ($i = $offset; $i -lt $limit; $i++) {
        if ($tracked[$i] -cnotmatch '^H 100(?:644|755) ([0-9a-f]{40}) 0\t([^"].*)$') {
            throw 'Expected ordinary tracked files in the producer fixture tree.'
        }
        $paths.Add($Matches[2])
        $expected.Add($Matches[1])
    }
    $files = $paths.ToArray()
    $actual = @(& git -C $repository hash-object --no-filters -- @files)
    if ($LASTEXITCODE -ne 0 -or ($actual -join ',') -cne ($expected -join ',')) {
        throw 'Checkout does not contain the original producer bytes.'
    }
}
foreach ($fixture in $Source.fixtures) {
    $path = Join-Path $repository $fixture.relativePath
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $fixture.sha256) {
        throw 'The producer fixture hash differs from the catalog.'
    }
}
return $absoluteRoot
