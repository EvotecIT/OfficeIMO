[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$previous = $env:OFFICEIMO_EMAIL_CORPUS_ROOT
$root = Join-Path ([IO.Path]::GetTempPath()) ('email-pin-' + [Guid]::NewGuid().ToString('N'))
$repo = Join-Path $root 'Example'
$path = Join-Path $repo 'samples/input.txt'
function Assert-Rejected([string] $Reason) {
    try { & "$PSScriptRoot/Test-EmailCorpusRevision.ps1" -Source $source }
    catch {
        if ($_.Exception.Message -like $Reason) { return }
        throw
    }
    throw "Accepted an invalid corpus ($Reason)."
}
try {
    $env:OFFICEIMO_EMAIL_CORPUS_ROOT = $root
    [void] [IO.Directory]::CreateDirectory((Split-Path $path))
    [IO.File]::WriteAllText($path, 'original')
    git init --quiet $repo
    $other = Join-Path $repo 'samples/other.txt'
    [IO.File]::WriteAllText($other, "other`n")
    git -C $repo config core.autocrlf false
    [IO.File]::WriteAllText((Join-Path $repo '.gitattributes'), "samples/encoded.txt working-tree-encoding=ISO-8859-1`n", [Text.UTF8Encoding]::new($false))
    $encoded = Join-Path $repo 'samples/encoded.txt'
    [IO.File]::WriteAllBytes($encoded, [byte[]]@(233, 10))
    git -C $repo add samples .gitattributes
    git -C $repo -c user.name=Example -c user.email=test@example.invalid -c core.hooksPath=/dev/null commit --no-gpg-sign --quiet -m 'Record example fixture'
    if ($LASTEXITCODE) { throw 'Cannot prepare example repository.' }
    $source = [PSCustomObject] @{
        repositoryFolder = 'Example'
        fixtureRoot = 'samples'
        revision = (git -C $repo rev-parse HEAD)
        fixtures = @(@{ relativePath = 'samples/input.txt'; sha256 = (Get-FileHash $path -Algorithm SHA256).Hash })
    }
    Assert-Rejected '*original producer bytes*'
    [IO.File]::WriteAllText((Join-Path $repo '.git/info/attributes'), "samples/encoded.txt -working-tree-encoding`n", [Text.UTF8Encoding]::new($false))
    Remove-Item -LiteralPath $encoded
    git -C $repo checkout-index --force --index samples/encoded.txt
    Push-Location $root
    try {
        $env:OFFICEIMO_EMAIL_CORPUS_ROOT = '.'
        $selected = & "$PSScriptRoot/Test-EmailCorpusRevision.ps1" -Source $source
        if ($selected -ne $root) { throw 'The verified root must be absolute.' }
    } finally {
        Pop-Location
        $env:OFFICEIMO_EMAIL_CORPUS_ROOT = $root
    }
    [IO.File]::WriteAllText($path, 'changed')
    Assert-Rejected '*not clean*'
    [IO.File]::WriteAllText($path, 'original')
    git -C $repo update-index --skip-worktree samples/other.txt
    Remove-Item -LiteralPath $other
    Assert-Rejected '*incomplete*'
    git -C $repo update-index --no-skip-worktree samples/other.txt
    git -C $repo config core.autocrlf true
    git -C $repo checkout-index --force --index samples/other.txt
    if ([IO.File]::ReadAllText($other) -ne "other`r`n") { throw 'Expected a CRLF checkout.' }
    Assert-Rejected '*original producer bytes*'
    git -C $repo config core.autocrlf false
    Remove-Item -LiteralPath $other
    git -C $repo checkout-index --force --index samples/other.txt
    $source.fixtures[0].sha256 = '0' * 64
    Assert-Rejected '*hash differs*'
    $source.revision = '0' * 40
    Assert-Rejected '*catalog revision*'
} finally {
    $env:OFFICEIMO_EMAIL_CORPUS_ROOT = $previous
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
