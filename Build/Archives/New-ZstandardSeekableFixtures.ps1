#Requires -Version 7.4
<#
.SYNOPSIS
Regenerates the independent Zstandard seekable-format fixtures with the reference seekable compressor.

.DESCRIPTION
Builds `seekable_compression` from a facebook/zstd source checkout (contrib/seekable_format/examples), writes
deterministic inputs, compresses them at the frame sizes and levels each fixture names, checks every output with
`zstd -t`, and records the zstd version, commands and SHA-256 hashes in manifest.json. The fixtures exercise a seek table
written by an independent producer: small and non-power-of-two frame sizes, a final short frame and several levels.

.PARAMETER ZstdSource
A checkout of https://github.com/facebook/zstd, for example `git clone --depth 1 --branch v1.5.7`. The library and the
example are built in place with make.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $ZstdSource,
    [string] $Destination = (Join-Path $PSScriptRoot '../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZstandardSeekable'),
    [string] $Zstd = 'zstd'
)

$ErrorActionPreference = 'Stop'
$Zstd = (Get-Command -Name $Zstd -CommandType Application -ErrorAction Stop | Select-Object -First 1).Source
$ZstdSource = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ZstdSource)
$Destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Destination)
$examples = [System.IO.Path]::Combine($ZstdSource, 'contrib', 'seekable_format', 'examples')

& make -s -C ([System.IO.Path]::Combine($ZstdSource, 'lib')) libzstd.a
if ($LASTEXITCODE -ne 0) { throw 'Building libzstd failed.' }
& make -s -C $examples seekable_compression
if ($LASTEXITCODE -ne 0) { throw 'Building seekable_compression failed.' }
$compressor = [System.IO.Path]::Combine($examples, 'seekable_compression')
$sourceVersion = (& git -C $ZstdSource describe --tags --always).Trim()

[void][System.IO.Directory]::CreateDirectory($Destination)
$inputs = [System.IO.Path]::Combine($Destination, 'inputs')
[void][System.IO.Directory]::CreateDirectory($inputs)

# Text with long and short repeats.
$text = [System.Text.StringBuilder]::new()
for ($line = 0; $line -lt 3000; $line++) {
    [void]$text.Append("Line $line of the harbour log: tide $($line % 17), wind $($line % 5) knots, buoy $($line % 41).`n")
}
[System.IO.File]::WriteAllBytes([System.IO.Path]::Combine($inputs, 'text.txt'), [System.Text.Encoding]::UTF8.GetBytes($text.ToString()))

# Text interleaved with pseudo-random bytes from a fixed linear congruential generator.
$mixed = [System.Collections.Generic.List[byte]]::new()
[uint32] $state = 12345
for ($chunk = 0; $chunk -lt 64; $chunk++) {
    $mixed.AddRange([System.Text.Encoding]::UTF8.GetBytes(("Chunk $chunk repeats its own words. " * 40)))
    for ($index = 0; $index -lt 900; $index++) {
        $state = [uint32](([uint64]$state * 1103515245 + 12345) % 4294967296)
        $mixed.Add([byte](($state -shr 16) -band 0xff))
    }
}
[System.IO.File]::WriteAllBytes([System.IO.Path]::Combine($inputs, 'mixed.bin'), $mixed.ToArray())

$fixtures = @(
    @{ File = 'text-frames4096-level3.zst'; Input = 'text.txt'; FrameSize = 4096; Level = 3 }
    @{ File = 'text-frames100000-level19.zst'; Input = 'text.txt'; FrameSize = 100000; Level = 19 }
    @{ File = 'mixed-frames65536-level1.zst'; Input = 'mixed.bin'; FrameSize = 65536; Level = 1 }
)

$records = foreach ($fixture in $fixtures) {
    $input = [System.IO.Path]::Combine($inputs, $fixture.Input)
    $output = [System.IO.Path]::Combine($Destination, $fixture.File)
    # The example writes <input>.zst next to its input.
    $written = "$input.zst"
    & $compressor $input $fixture.FrameSize $fixture.Level | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "seekable_compression failed for $($fixture.File)." }
    Move-Item -LiteralPath $written -Destination $output -Force
    & $Zstd -q -t $output
    if ($LASTEXITCODE -ne 0) { throw "zstd -t rejected $($fixture.File)." }
    [ordered]@{
        file = $fixture.File
        input = "inputs/$($fixture.Input)"
        frameSize = $fixture.FrameSize
        level = $fixture.Level
        command = "seekable_compression inputs/$($fixture.Input) $($fixture.FrameSize) $($fixture.Level)"
        sha256 = (Get-FileHash -LiteralPath $output -Algorithm SHA256).Hash.ToLowerInvariant()
        inputSha256 = (Get-FileHash -LiteralPath $input -Algorithm SHA256).Hash.ToLowerInvariant()
    }
}

[ordered]@{
    producer = "facebook/zstd $sourceVersion contrib/seekable_format/examples/seekable_compression"
    checker = (& $Zstd --version).Trim()
    fixtures = @($records)
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath ([System.IO.Path]::Combine($Destination, 'manifest.json')) -Encoding utf8NoBOM
