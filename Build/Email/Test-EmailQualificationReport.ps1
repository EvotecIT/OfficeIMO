# Exercise the report boundary without opening mail stores or launching external producers.
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = Join-Path ([IO.Path]::GetTempPath()) ('email-report-' + [Guid]::NewGuid().ToString('N'))
function dotnet {
    $global:LASTEXITCODE = 0
    if ($args[0] -eq '--version') { return '10.0.100' }
    if ($args[0] -ne 'test') { throw 'Unexpected command.' }
    $directory = $args[[Array]::IndexOf($args, '--results-directory') + 1]
    $name = Split-Path $directory -Leaf
    if ($name -eq 'PrivateStores') { throw 'private-marker/mailbox.ost' }
    if ($name -ne 'LibPff') { throw 'Unexpected test selection.' }
    $test = 'OfficeIMO.Email.Store.Tests.LibPffPstWriterInteropTests.GeneratedUnicodePstCanBeInspectedAndSemanticallyExportedByLibPff'
    $xml = @"
<TestRun>
  <ResultSummary><Counters total="1" passed="1" failed="0" notExecuted="0"/></ResultSummary>
  <Results><UnitTestResult testName="$test" outcome="Passed"/></Results>
</TestRun>
"@
    [IO.File]::WriteAllText((Join-Path $directory 'LibPff.trx'), $xml)
}

$previous = $env:OFFICEIMO_EMAIL_CORPUS_ROOT
try {
    $env:OFFICEIMO_EMAIL_CORPUS_ROOT = Join-Path $root 'input'
    [void] [IO.Directory]::CreateDirectory((Join-Path $env:OFFICEIMO_EMAIL_CORPUS_ROOT 'MSGReader'))
    $rootOutput = Join-Path $root 'output'
    try {
        & "$PSScriptRoot/Test-EmailInteroperability.ps1" -Lane LibPff,PrivateStores,MsgReader -OutputPath $rootOutput -Configuration private-marker
        throw 'A failed store check was accepted.'
    } catch {
        if ($_.Exception.Message -ne 'One or more requested email qualification lanes failed.') { throw }
    }
    $local = Get-Content (Join-Path $rootOutput 'qualification.json') -Raw | ConvertFrom-Json
    if (($local.lanes | Where-Object lane -eq PrivateStores).reason -ne 'private-marker/mailbox.ost') {
        throw 'Missing local diagnostic.'
    }
    if (($local.lanes | Where-Object lane -eq MsgReader).reason -notlike '*catalog revision*') {
        throw 'A producer without the required revision reached the test host.'
    }
    $raw = Get-Content (Join-Path $rootOutput 'coverage.json') -Raw
    if ($raw -match 'private-marker|\.trx') { throw 'Local data escaped into the coverage report.' }
    $coverage = $raw | ConvertFrom-Json
    $platform = if ($IsMacOS) { 'macOS' } elseif ($IsLinux) { 'Linux' } else { 'Windows' }
    if ($coverage.platform -ne $platform -or
        $coverage.osVersion -ne [Environment]::OSVersion.Version.ToString() -or
        $coverage.framework -ne 'net10.0' -or $coverage.sourceCommit -ne $local.sourceCommit -or
        $coverage.status -ne 'failed' -or $coverage.lanes.LibPff -ne 'passed' -or
        $coverage.lanes.PrivateStores -ne 'failed' -or $coverage.lanes.Outlook -ne 'disabled') {
        throw 'Coverage does not reflect the host and executed tests.'
    }
} finally {
    $env:OFFICEIMO_EMAIL_CORPUS_ROOT = $previous
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
