# OfficeIMO.Archives ZIP benchmarks

This opt-in benchmark project measures `ArchiveReader.Open` followed by
`ArchiveReader.Traverse`, OfficeIMO's guarded and deterministic ZIP metadata
traversal, against direct `System.IO.Compression` traversal of the same
safe archive. Both lanes open the same in-memory package, sort entries ordinally,
exclude directory entries, and materialize the same entry fields.

The platform lane deliberately omits OfficeIMO's path-traversal, depth,
entry-count, total-size, per-entry-size, and expansion-ratio policy. Ratios are
therefore the cost of that additional safety contract, not a claim that the raw
platform API provides equivalent protections. This workload remains an opt-in
policy-overhead diagnostic and is excluded from the published library-comparison
catalog.

On `net10.0` a OneArchive 1.3.2 lane (the package ships `net10.0` only) lists
the same archive through `Archive.Open` with `Format = ArchiveFormat.Zip` and
`EnumerateEntries()`, keeping regular files and sorting them ordinally. It runs
with OneArchive's default `ArchiveLimits` (entry count, declared total size,
path length and depth) and central-directory consistency checks, which apply
while reading. OneArchive's path-traversal rules apply only when extracting,
so this lane does not filter unsafe names the way OfficeIMO does. ZIP's DOS
timestamps carry no time zone: OneArchive reads them as UTC, while OfficeIMO and
`System.IO.Compression` read them as local time. The OneArchive lane reads the
stored DOS value as local time when the entry has no extended or NTFS
timestamp record, so all lanes compare the same stored field.

Before timing, validation requires exact agreement on ordered paths, names,
directory flags, depth, uncompressed lengths, UTC timestamps, total bytes, and a
SHA-256 structural fingerprint. The corpus contains 24, 512, and 4,000 files in
reverse package order, plus excluded directory entries, so deterministic sorting
is exercised by both implementations.

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Archives.Benchmarks -- validate
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Archives.Benchmarks -- --filter '*ZipTraversalComparisonBenchmarks*'
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Archives.Benchmarks -- --evidence --repeat 3 --json .benchmark-artifacts\zip\evidence.json
```

BenchmarkDotNet reports elapsed time and managed allocations. The isolated
evidence runner additionally records input archive size and sampled peak managed
heap growth. ZIP creation is corpus setup and is not measured; these
benchmarks cover reading only.

The project stays outside `OfficeIMO.slnx` so performance tooling does not affect
normal restore, build, test, or package dependencies.

## Verified member copying

`VerifiedZipCopy` compares `OpenRead` followed by SHA-256 hashing with `CopyTo`
into a hashing destination. Both inspect the same 16 MiB Deflate member and
validate the complete result against its original SHA-256 in setup. Creation is
outside measurement. `CopyTo` includes private decoded-spool I/O; `OpenRead`
retains the complete decoded member array. This is an allocation and elapsed-time
tradeoff, not a peak-RSS bound or a throughput guarantee.

```sh
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Archives.Benchmarks -- --filter '*VerifiedZipCopy*' --artifacts "$scratch/verified-copy"
```

## Comparisons for the website

Four benchmark classes in `Comparisons` are the archive and compression comparisons for
[officeimo.com/benchmarks](https://officeimo.com/benchmarks/zip/). They reuse the
lanes described under [Codecs and containers](#codecs-and-containers), except where
those don't do equal work:

- A tar reader stops before the checksum that follows the archive in a gzip or
  Zstandard stream. These lanes read the stream to its end, so all verify it, and the
  Zstandard streams carry a checksum.
- SharpCompress returns 7z content without checking it, so its lane compares the CRC-32.
- SharpCompress 0.50.12 can't read a tar from its own gzip stream, so its tar.gz lane
  decompresses the tar to memory first. That takes about as long as its usual reader.
  Doing the same for tar.zst takes longer than its usual reader, which never reaches
  the checksum, so SharpCompress takes no part in reading tar.zst.
- OneArchive is read with its sequential reader. Opening entries one by one starts a
  compressed tar again for each file.
- Brotli is added at quality 4, the default in .NET. OneCompress defaults to 11.

| Class | Work | Inputs |
| --- | --- | --- |
| `ArchiveReadBenchmarks` | Read every file of a ZIP, tar.gz, tar.zst or 7z archive | 96 documents, 1,500 source files |
| `ArchiveCreateBenchmarks` | Create the same archives at the usual level | the same |
| `DecompressBenchmarks` | Decompress gzip, Zstandard, bzip2, xz or Brotli | 4 MiB of text, 4 MiB of JSON |
| `CompressBenchmarks` | Compress to the same formats at the usual level | the same |

Each library runs only for the formats it has. Setup compares every output with the
input, opens created files with every other library, and requires each reading lane to
reject content with one changed byte (Brotli has no checksum to test). It stops when
the outputs of one format differ in size by more than 10%, because then the libraries
did not compress equally hard.

RAR is not compared here: no library can write it, and the RAR files in this
repository are too small to time.

```sh
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Archives.Benchmarks -- --filter '*ArchiveReadBenchmarks*' --job Dry
```

## Codecs and containers

The `codecs` and `containers` commands compare whole-payload compression and
archive reading and writing. Every output is decoded and compared with the input
bytes before timing. An archive far larger than the reference writer's fails too,
because that writer stored the content instead of compressing it.

```sh
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Archives.Benchmarks -- codecs --codec xz --no-large
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Archives.Benchmarks -- containers --format 7z-lzma2 --no-large
```

On `net10.0` Meziantou.Framework.Compression 1.0.7 takes part in xz and bzip2, in
writing stored and Deflate ZIP and LZMA2 7z archives, and in reading ZIP, 7z, RAR5,
tar.gz and tar.zst. It has no gzip, zstd or LZ4 encoder on .NET 10 and does not
write tar.

Every ZIP and gzip reading lane checks the recorded CRC-32, and a run stops if one
accepts a wrong checksum. System.IO.Compression, SharpCompress and SharpZipLib return
ZIP content without that check, and SharpCompress returns gzip content without it, so
their lanes make it with `System.IO.Hashing`. Compressed TAR lanes go through the
archive once and read to the end of the compressed stream, where the checksum is. Two
differences remain. OfficeIMO first copies the input, so that a stream that changes
later cannot change what was checked, and it checks every path, limit and collision;
the other lanes read the caller's stream directly. System.Formats.Tar, Meziantou and
SharpCompress also accept a TAR header whose checksum is wrong, which OfficeIMO and
OneArchive reject.

Use a task-owned scratch directory for output and `TMPDIR`/`TEMP` for spool files.
The short job uses one launch, one warmup and three measured iterations; results
are workload- and host-specific. The [qualification record](../../Build/Archives/README.md)
links the retained sample evidence.
