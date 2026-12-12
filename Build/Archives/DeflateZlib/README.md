# Managed Deflate against the runtime's zlib

OfficeIMO.Archives writes ZIP, TAR, gzip and MSZIP CAB data with its own Deflate encoder, so the bytes don't depend on
which zlib a platform ships. This run measures what that costs against `System.IO.Compression`, which on .NET 10 uses
zlib-ng, on the gzip lanes of the codec comparison.

[`gzip-apple-m4-net10.md`](gzip-apple-m4-net10.md) is the complete report.

## Setup

- Apple M4 Mac mini, 24 GB, macOS, idle (1-minute load under 4 at the start).
- .NET 10.0.15 runtime, `net10.0` Release build of `Sources/OfficeIMO.Archives.Benchmarks` at the master revision
  of 11 December 2026.
- Command: `dotnet OfficeIMO.Archives.Benchmarks.dll codecs --codec gzip --output gzip.md`.
- Corpus: `CodecCorpus.StreamInputs`, fixed-seed text, JSON, CSV, spreadsheet XML and random bytes at 64 KiB and
  4 MiB, and a 100 MiB mixed file.
- Before timing, every encoder's output was decoded by every decoder and matched the input byte for byte. Times and
  allocations are the minimum of 7 rounds (3 for the 100 MiB file), with the lanes in rotating order and small inputs
  repeated within a round.

## Compression

Ratio is compressed size over input size; lower is smaller. MiB/s is input bytes per second.

| Input | OfficeIMO default | zlib default | OfficeIMO fastest | zlib fastest | OfficeIMO best | zlib best |
| --- | --- | --- | --- | --- | --- | --- |
| mixed/100MiB | 159 MiB/s, 40.1 % | 110 MiB/s, 39.9 % | 318 MiB/s, 43.3 % | 305 MiB/s, 51.4 % | 73 MiB/s, 39.4 % | 55 MiB/s, 39.7 % |
| text/4MiB | 116 MiB/s, 31.8 % | 88 MiB/s, 31.0 % | 270 MiB/s, 34.0 % | 407 MiB/s, 44.2 % | 38 MiB/s, 30.8 % | 41 MiB/s, 31.2 % |
| json/4MiB | 196 MiB/s, 16.9 % | 186 MiB/s, 16.4 % | 417 MiB/s, 20.8 % | 624 MiB/s, 26.0 % | 110 MiB/s, 16.3 % | 99 MiB/s, 16.1 % |
| csv/4MiB | 107 MiB/s, 30.8 % | 111 MiB/s, 31.1 % | 225 MiB/s, 35.8 % | 346 MiB/s, 47.7 % | 54 MiB/s, 30.1 % | 51 MiB/s, 30.6 % |
| sheet-xml/4MiB | 190 MiB/s, 20.2 % | 148 MiB/s, 19.8 % | 336 MiB/s, 24.8 % | 511 MiB/s, 32.7 % | 89 MiB/s, 19.0 % | 44 MiB/s, 19.7 % |
| media/4MiB | 648 MiB/s, 100.0 % | 85 MiB/s, 100.0 % | 670 MiB/s, 100.0 % | 146 MiB/s, 105.5 % | 651 MiB/s, 100.0 % | 76 MiB/s, 100.0 % |

- At the default level the managed encoder is faster than zlib on every input except the 4 MiB CSV (4 % slower), and
  its output is within 0.8 points of zlib's size.
- At Fastest it is 33 to 35 % slower than zlib on 4 MiB text-like inputs, and as fast on the 100 MiB file, with much
  smaller output: zlib-ng's fastest mode gives up 5 to 12 points of ratio for its speed.
- At Best the managed encoder's output is smaller than zlib's on every compressible input except the 4 MiB JSON
  (0.2 points larger). Smallest takes 1.1 to 5 times as long as Best for under a point of ratio.
- On incompressible data the managed encoder detects that matches don't pay and stores the blocks at about 650 MiB/s:
  5 to 9 times zlib's speed at the default level and above, and 3.5 to 4.6 times at Fastest and Fast.
- Allocation: the managed encoder allocates about 1 MiB of fixed state per stream, against zlib's 0.05 MiB for a
  64 KiB input. From 4 MiB up, at the default level, the two are within 1.4 times of each other; Smallest allocates
  up to 2.7 times what zlib's Best does (text/4MiB: 8.88 MiB against 3.25 MiB).

## Decompression

Every decoder reads the zlib default output.

| Input | OfficeIMO | zlib |
| --- | ---: | ---: |
| mixed/100MiB | 588 MiB/s | 862 MiB/s |
| text/4MiB | 436 MiB/s | 581 MiB/s |
| json/4MiB | 728 MiB/s | 1,256 MiB/s |
| csv/4MiB | 403 MiB/s | 590 MiB/s |
| sheet-xml/4MiB | 606 MiB/s | 1,026 MiB/s |
| text/64KiB | 287 MiB/s | 884 MiB/s |
| json/64KiB | 817 MiB/s | 1,689 MiB/s |

The managed decoder runs at 0.58 to 0.75 times zlib's speed on 4 MiB and larger inputs, and at a third to a half of it
on 64 KiB inputs, where its per-stream setup weighs more.

## Reproducing

```sh
dotnet build Sources/OfficeIMO.Archives.Benchmarks/OfficeIMO.Archives.Benchmarks.csproj -c Release -f net10.0
dotnet Sources/OfficeIMO.Archives.Benchmarks/bin/Release/net10.0/OfficeIMO.Archives.Benchmarks.dll codecs --codec gzip --output gzip.md
```

Results are specific to the machine and runtime. Run on an idle machine; the benchmark project stays outside
`OfficeIMO.slnx` and CI.
