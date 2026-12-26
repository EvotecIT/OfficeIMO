<#
.SYNOPSIS
Refreshes the pinned test suites used by the JSONPath and JSON Patch conformance tests.

.DESCRIPTION
Clones https://github.com/jsonpath-standard/jsonpath-compliance-test-suite and
https://github.com/json-patch/json-patch-tests, checks out the pinned commits, copies only the test cases with the
licence texts, and rewrites the manifest.json of each suite. json-patch-tests states its licence (Apache-2.0) in its
README, which is copied, and has no licence file; LICENSE.Apache-2.0.txt beside it is the standard text and is kept.
Pass a new commit to move a pin.
#>
[CmdletBinding()]
param(
    [string] $JsonPathCommit = '9c3681e0822c4ac3c806c5c9b07c3737bc7d82be',
    [string] $JsonPatchCommit = '2a928f9044aad35c74e2788d498bcf2c6b91adea'
)

$ErrorActionPreference = 'Stop'
$suites = @(
    @{ Folder = 'jsonpath-compliance-test-suite'; Source = 'https://github.com/jsonpath-standard/jsonpath-compliance-test-suite'; Commit = $JsonPathCommit; License = 'BSD-2-Clause'; Files = 'cts.json', 'LICENSE', 'NOTICE' }
    @{ Folder = 'json-patch-tests'; Source = 'https://github.com/json-patch/json-patch-tests'; Commit = $JsonPatchCommit; License = 'Apache-2.0'; Files = 'tests.json', 'spec_tests.json', 'README.md' }
)

foreach ($suite in $suites) {
    $target = Join-Path $PSScriptRoot $suite.Folder
    $work = Join-Path ([IO.Path]::GetTempPath()) ($suite.Folder + '-' + [guid]::NewGuid().ToString('N'))
    try {
        git clone --quiet $suite.Source $work
        if ($LASTEXITCODE -ne 0) { throw "git clone failed for $($suite.Source)." }
        git -C $work checkout --quiet $suite.Commit
        if ($LASTEXITCODE -ne 0) { throw "Commit $($suite.Commit) was not found." }
        $commitDate = (git -C $work log -1 --format=%cI).Trim()

        New-Item -ItemType Directory -Force -Path $target | Out-Null
        foreach ($file in $suite.Files) { Copy-Item (Join-Path $work $file) (Join-Path $target $file) -Force }

        $manifest = [ordered]@{
            source     = $suite.Source
            commit     = $suite.Commit
            commitDate = $commitDate
            license    = $suite.License
            files      = @($suite.Files)
        }
        $json = ($manifest | ConvertTo-Json) -replace "`r`n", "`n"
        [IO.File]::WriteAllText((Join-Path $target 'manifest.json'), $json + "`n", [Text.UTF8Encoding]::new($false))
        Write-Host "Imported $($suite.Folder) at $($suite.Commit)."
    }
    finally {
        if (Test-Path $work) { Remove-Item $work -Recurse -Force }
    }
}
