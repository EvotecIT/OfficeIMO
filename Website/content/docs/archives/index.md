---
title: "ZIP, TAR, CAB and MSI Archives"
description: "Read, verify and safely extract ZIP, 7z, RAR5, TAR, gzip, CAB and MSI files, and create reproducible unencrypted ZIP and TAR archives, in managed .NET."
order: 58
meta.seo_title: "Create and extract ZIP, TAR, CAB and MSI files in C#"
verified: 2026-12-08
---

`OfficeIMO.Archives` inspects ZIP and Microsoft Cabinet archives and ordinary Windows Installer (MSI) databases, reads complete verified members into memory and extracts payloads to disk. It also reads and extracts 7z, RAR5, TAR, .tar.gz and gzip files, and creates ZIP, TAR and gzip archives. Unencrypted ZIP, TAR and gzip output depends only on its input; WinZip AES encryption adds random salts, so encrypted ZIP bytes differ between runs. It is fully managed, needs no native archive tools and never runs installer actions, scripts or custom actions.

```shell
dotnet add package OfficeIMO.Archives
```

Targets .NET Standard 2.0, .NET 10 and .NET Framework 4.7.2.

## Inspect and read members

`ArchiveInspector.Open` builds an ordinal-preserving inventory without decoding payloads. Reads then return complete, length-verified streams, checking every ZIP CRC and each CAB frame checksum that is present (zero-checksum CAB frames have nothing to check); a failed read returns nothing partial.

```csharp
using OfficeIMO.Archives;

using var inspection = ArchiveInspector.Open("AdministrativeTemplates.msi", new ArchiveInspectionOptions {
    MaxInputBytes = 128L * 1024 * 1024,
    MaxEntryBytes = 16L * 1024 * 1024,
    MaxExpandedBytes = 256L * 1024 * 1024
});

var ordinals = inspection.Entries
    .Where(entry => entry.CanRead && entry.AuthoredPath?.EndsWith(".admx", StringComparison.OrdinalIgnoreCase) == true)
    .Select(entry => entry.Ordinal).ToArray();

var plan = inspection.PlanRead(ordinals);
Console.WriteLine($"Selected {plan.SelectedBytes} bytes, decoding {plan.DecodedBytes} bytes");

using var batch = inspection.ReadMembers(ordinals, maxSelectedBytes: 64L * 1024 * 1024);
foreach (var member in batch.Members)
    Console.WriteLine($"{member.Entry.AuthoredPath}: {member.Content.Length} bytes");
```

Entries keep ZIP central-directory order, CAB file order or MSI File-table order. Duplicate names and MSI aliases stay separate and are selected by ordinal. `PlanRead` estimates cost without decoding, and `ReadMembers` decodes each selected cabinet folder once. `Verify()` returns `Verified`, `Unsupported` or `Invalid` per member, and `CopyTo` writes one verified member to a stream.

## Extract to disk

```csharp
using OfficeIMO.Archives;

var result = ArchiveExtractor.Extract("AdministrativeTemplates.msi", "extracted-templates",
    new ArchiveExtractionOptions {
        IncludeFile = path => path.EndsWith(".admx", StringComparison.OrdinalIgnoreCase)
                           || path.EndsWith(".adml", StringComparison.OrdinalIgnoreCase),
        MaxInputBytes = 128L * 1024 * 1024,
        MaxExpandedBytes = 256L * 1024 * 1024
    });

foreach (var file in result.Files)
    Console.WriteLine($"{file.RelativePath}: {file.Length} bytes");
```

The format is detected from bytes, not the file name. The destination must be absent or empty: files are written to a sibling staging directory, verified, then moved into place. Paths are checked for traversal, absolute paths, alternate data streams, reserved device names and case collisions before anything is written. A failure or cancellation removes staging output.

## Read archive content in memory

```csharp
using OfficeIMO.Archives;

using var archive = ArchiveInspector.Open("package.zip", new ArchiveInspectionOptions {
    MaxEntryBytes = 8L * 1024 * 1024
});
var files = archive.ReadFiles(entry => entry.Path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
foreach (var file in files)
    Console.WriteLine($"{file.Entry.Path}: {file.Data.Length} bytes");
```

`ReadFiles` works for every format the inspector opens, applies the same name, path and checksum rules as extraction and creates no files. `archive.Traverse()` selects members within traversal limits and reports ingestion warnings without decoding content.

## Create ZIP and TAR archives

```csharp
using OfficeIMO.Archives;

ZipArchiveWriter.CreateFromDirectory("site", "site.zip");
TarArchiveWriter.CreateFromDirectory("site", "site.tar.gz", new TarArchiveWriterOptions { Compression = ArchiveCompression.GZip });

ZipArchiveWriter.Create("report.zip", new[] {
    ArchiveWriteEntry.Directory("data"),
    ArchiveWriteEntry.File("data/summary.csv", () => File.OpenRead("summary.csv"))
}, new ZipArchiveWriterOptions { Timestamp = ArchiveTimestamp.FromSourceDateEpoch() });
```

The same input gives the same bytes on Windows, macOS and Linux and on every target framework: Deflate uses a managed encoder rather than the platform's zlib, timestamps are fixed (or taken from `SOURCE_DATE_EPOCH`), attributes are constant and folder entries are sorted. ZIP members are stored or Deflate-compressed with UTF-8 names and ZIP64 only where sizes, offsets or counts need it. TAR uses ustar headers and adds pax records only for long or non-ASCII names, large sizes and out-of-range times. Names go through the same safety checks as extraction.

## Read TAR and gzip

```csharp
using var archive = ArchiveInspector.Open("site.tar.gz");
Console.WriteLine(archive.Format); // Tar+GZip
foreach (ArchiveEntry entry in archive.Entries)
    Console.WriteLine($"{entry.Kind} {entry.Path} {entry.LinkTarget}");
var files = archive.ReadFiles();
ArchiveExtractor.Extract("site.tar.gz", "site-copy");
```

ustar, pax, GNU long names and base-256 numbers and v7 headers are read with every header checksum checked. Symbolic and hard links and device records are listed with their targets but never created; extraction fails if one is selected. `GZipArchive` reads concatenated gzip members with CRC-32 and length checks and writes gzip with the same deterministic encoder.

## Read documents inside large archives

`OfficeIMO.Reader.Archives` reads the documents inside an archive for search and ingestion, and extracts nothing to disk. ZIP, 7z, RAR, TAR and ISO files given as a path are read in place without a copy; CAB and MSI files are read into memory. The Reader lists the archive, applies its limits to that list and decodes only the selected members: one at a time for ZIP, TAR, ISO and single compressed files, and all selected members together for 7z, CAB, MSI and solid RAR groups. Compressed TAR streams are decoded to a private temporary file once the decoded TAR passes 8 MiB, and stream inputs are snapshotted (in memory up to 64 MiB when the stream reports its length, otherwise a private temporary file), so pass a path for large archives.

By default an archive above 512 MiB is refused before it is read. A member above 128 MiB is skipped with a warning and the rest are read; once the selected members reach 512 MiB, a ZIP stops with a warning and any other archive ends the read. 7z, CAB and MSI check those member limits per folder while listing, so there a member over the limit ends the read. Each read also has a cumulative operation budget (1 GiB of input, 1 GiB selected, 2 GiB decoded, 4 GiB of decompression work, where a ZIP member costs its compressed bytes plus twice its decoded bytes), and exhausting it ends the read with `ReaderResourceLimitException`. To read a 1 GB ZIP, raise all three for archives you trust:

```csharp
const long GiB = 1024L * 1024 * 1024;
var reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers(new ReaderAllOptions {
        Archives = new ReaderArchiveOptions {
            MaxInputBytes = 2 * GiB,
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits {
                MaxInputBytes = 2 * GiB, MaxSelectedBytes = 4 * GiB, MaxExpandedBytes = 4 * GiB, MaxDecompressionWorkBytes = 12 * GiB
            })
        },
        ArchiveTraversal = new ArchiveTraversalOptions { MaxEntryBytes = 512L * 1024 * 1024, MaxExpandedBytes = 4 * GiB }
    })
    .Build();
foreach (ReaderChunk chunk in reader.Enumerate("exports.zip"))
    Console.WriteLine($"{chunk.Location.Path}: {chunk.Text.Length} characters");
```

```powershell
$limits = [OfficeIMO.Archives.ArchiveOperationLimits]@{ MaxInputBytes = 2GB; MaxSelectedBytes = 4GB; MaxExpandedBytes = 4GB; MaxDecompressionWorkBytes = 12GB }
$archive = [OfficeIMO.Reader.Archives.ReaderArchiveOptions]@{ MaxInputBytes = 2GB; OperationBudget = [OfficeIMO.Archives.ArchiveOperationBudget]::new($limits) }
$traversal = [OfficeIMO.Archives.ArchiveTraversalOptions]@{ MaxEntryBytes = 512MB; MaxExpandedBytes = 4GB }
Read-OfficeDocument ./exports.zip -Options $archive, $traversal -As Text
```

A budget you pass keeps counting across every read that uses it, so create a new one for each large read. The [archive handler guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.Archives/README.md#large-archives) lists every limit and its default.

## What it covers

| Container | Supported profile |
|---|---|
| ZIP | Single-disk archives with stored, Deflate, Deflate64, bzip2, LZMA, Zstandard or XZ members, ZIP64 and UTF-8 names. Stored and Deflate members can use ZipCrypto or WinZip AES when `Password` is set. Legacy code pages only through an explicit `ZipLegacyCodePage` |
| 7z | Copy, LZMA and LZMA2, optionally followed by Delta, BCJ, ARM or ARM64 filters; BCJ2; BZip2, Deflate and Deflate64 in simple folders; AES-encrypted payloads and headers; solid folders and split volumes. `ArchiveInspector.Open` lists the file table and `ReadFiles` returns complete verified files. |
| RAR 5 | Stored files and version-0 compression methods 1–5, including solid groups and ordered split volumes, with CRC-32 or BLAKE2sp. Compressed members need a known unpacked size and a dictionary of at most 64 MiB. The inspection lists entries and the archive comment, and `ReadFiles` returns verified data. Pass paths in volume order to `ArchiveExtractor.ExtractVolumes` for extraction. |
| CAB | Single cabinets with Store, MSZIP and LZX compression |
| TAR | ustar, pax, GNU and v7 headers, plain or gzip-compressed; regular files and directories are extracted, links and devices are listed only |
| gzip | Single and concatenated RFC 1952 members |
| MSI | Ordinary installer databases with Directory, Component, File and Media tables and embedded cabinets; raw storage streams are listed |

Every operation is bounded: input size, entry count, per-member and aggregate expansion, decompression work, MSI metadata and path length and depth. Pass one `ArchiveOperationBudget` to related operations, and `CreateNested()` to child containers, to share those limits. Quota failures throw `OfficeInspectionResourceLimitException` with the exact limit name; malformed content throws `ArchiveCorruptionException`. Set `MaxCompressionRatio` to also reject reads that expand beyond that multiple of the compressed bytes.

## Limits

- PKWARE strong encryption and other compression methods are rejected. Prepended self-extracting stubs are rejected unless you allow a passive prefix with `MaxZipPrefixBytes` or `MaxSevenZipPrefixBytes`. Ambiguous ZIP layouts fail rather than being guessed.
- Cabinet sets, continued records and Quantum compression are not supported.
- Sparse and multi-volume TAR members are rejected.
- Encrypted BCJ2 folders, other 7z filter graphs and 7z anti-items are unsupported. Brotli and RAR5 compression outside version-0 methods 1–5 are not supported. The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md) lists the legacy RAR, encrypted RAR5, XZ and Zstandard profiles.
- External MSI cabinets and loose source files are listed with diagnostics but never opened. Transforms, patches, features, conditions and properties are not evaluated, so extraction shows the authored layout rather than a simulated installation.
- CAB checksums and ZIP CRC-32 detect corruption; they do not prove authenticity.
- Limits bound logical data, not process peak memory.

See the [OfficeIMO.Archives README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/README.md) and the [OfficeIMO.Archives support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md).
