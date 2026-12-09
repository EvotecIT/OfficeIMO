#Requires -Version 7.0
<#
.SYNOPSIS
Regenerates RFC 7932 fixtures with the Brotli 1.2.1 CLI.

.DESCRIPTION
Pipes deterministic input to the CLI to preserve the requested window bits.
Replays each result through the CLI decoder and checks the decoded SHA-256.
#>
[CmdletBinding()]
param(
    [string] $Destination = (Join-Path $PSScriptRoot '../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentBrotli'),
    [string] $Brotli = 'brotli'
)

$ErrorActionPreference = 'Stop'
$tool = (Get-Command $Brotli -CommandType Application).Source
$version = (& $tool --version)
if ($version -ne 'brotli 1.2.1') { throw "Expected brotli 1.2.1, got $version." }
$Destination = [IO.Path]::GetFullPath($Destination)
New-Item -ItemType Directory -Force -Path $Destination | Out-Null

function Get-Hash([byte[]] $Bytes) {
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($Bytes)).ToLowerInvariant()
}

function Invoke-Brotli([byte[]] $Bytes, [string[]] $Arguments, [string] $Output) {
    $info = [Diagnostics.ProcessStartInfo]::new($tool)
    $info.UseShellExecute = $false
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    foreach ($argument in $Arguments + @('-c')) { $info.ArgumentList.Add($argument) }
    $process = [Diagnostics.Process]::Start($info)
    $destinationStream = [IO.File]::Create($Output)
    try {
        $copy = $process.StandardOutput.BaseStream.CopyToAsync($destinationStream)
        $process.StandardInput.BaseStream.Write($Bytes, 0, $Bytes.Length)
        $process.StandardInput.Close()
        [void]$copy.GetAwaiter().GetResult()
        $process.WaitForExit()
        if ($process.ExitCode -ne 0) { throw "Brotli failed for $Output." }
    } finally {
        $destinationStream.Dispose()
        $process.Dispose()
    }
}

function Get-WindowBits([byte] $Header) {
    if (($Header -band 1) -eq 0) { return 16 }
    $short = ($Header -shr 1) -band 7
    if ($short -ne 0) { return 17 + $short }
    $long = ($Header -shr 4) -band 7
    if ($long -eq 0) { return 17 }
    return 8 + $long
}

$corpus = [Text.StringBuilder]::new()
for ($i = 0; $i -lt 6000; $i++) {
    [void]$corpus.Append("Record $i, internationalization and documentation, zażółć gęślą jaźń, 日本語, $($i % 31)/$($i % 73)`n")
}
[byte[]] $mixed = [Text.Encoding]::UTF8.GetBytes($corpus.ToString())
[byte[]] $entropy = [byte[]]::new(2048)
[uint32] $state = 719
for ($i = 0; $i -lt $entropy.Length; $i++) {
    $state = [uint32](([uint64]$state * 1664525 + 1013904223) -band 0xffffffffL)
    $entropy[$i] = [byte]($state -shr 24)
}

$records = @()
$checkPath = Join-Path ([IO.Path]::GetTempPath()) ("officeimo-brotli-" + [Guid]::NewGuid().ToString('N'))
function Write-Fixture([string] $Name, [byte[]] $Bytes, [string[]] $CliArguments, [int] $Window, [string] $Profile) {
    $output = Join-Path $Destination $Name
    Invoke-Brotli $Bytes $CliArguments $output
    $compressed = [IO.File]::ReadAllBytes($output)
    if ((Get-WindowBits $compressed[0]) -ne $Window) { throw "Unexpected window bits for $Name." }
    Invoke-Brotli $compressed @('-d') $checkPath
    $digest = Get-Hash $Bytes
    if ((Get-Hash ([IO.File]::ReadAllBytes($checkPath))) -ne $digest) { throw "Round trip differs for $Name." }
    [ordered]@{
        file = $Name
        command = "brotli $($CliArguments -join ' ') -c"
        windowBits = $Window
        profile = $Profile
        sha256 = Get-Hash $compressed
        expandedBytes = $Bytes.Length
        expandedSha256 = $digest
    }
}

try {
    # The CLI's two fastest modes raise windows below 18. Pair them with windows 18 and 19.
    $qualities = @(2, 3, 4, 5, 6, 7, 8, 9, 0, 1, 10, 11, 6, 7, 8)
    for ($window = 10; $window -le 24; $window++) {
        $quality = $qualities[$window - 10]
        $records += Write-Fixture "q$quality-w$window.br" $mixed @('-q', "$quality", '-w', "$window") $window 'multilingual records'
    }
    $records += Write-Fixture 'dictionary.br' ([Text.Encoding]::ASCII.GetBytes('internationalization')) @('-q', '11', '-w', '22') 22 'static dictionary word'
    $records += Write-Fixture 'uncompressed.br' $entropy @('-q', '2', '-w', '16') 16 'uncompressed meta-block'
    $records += Write-Fixture 'metadata.br' ([Text.Encoding]::ASCII.GetBytes("name,value`nalpha,1`n")) @('-q', '6', '-w', '22', '-C', 'b2ZmaWNlaW1vIGJyb3RsaQ==') 22 'metadata before content'
    $records += Write-Fixture 'empty.br' ([byte[]]::new(0)) @('-q', '11', '-w', '22') 22 'empty stream'

    # These three fields are enough to distinguish the intended raw and metadata block profiles.
    $raw = [IO.File]::ReadAllBytes((Join-Path $Destination 'uncompressed.br'))
    $firstRawHeader = [int]$raw[0] -bor ([int]$raw[1] -shl 8) -bor ([int]$raw[2] -shl 16)
    if (($firstRawHeader -band 0x10000e) -ne 0x100000) { throw 'Expected an uncompressed first meta-block.' }
    $metadata = [IO.File]::ReadAllBytes((Join-Path $Destination 'metadata.br'))
    if (($metadata[0] -band 0x70) -ne 0x60) { throw 'Expected a metadata first meta-block.' }

    [IO.File]::WriteAllText(
        (Join-Path $Destination 'manifest.json'),
        (([ordered]@{ producer = $version; fixtures = $records } | ConvertTo-Json -Depth 4).Replace("`r`n", "`n") + "`n"),
        [Text.UTF8Encoding]::new($false))
} finally {
    [IO.File]::Delete($checkPath)
}
