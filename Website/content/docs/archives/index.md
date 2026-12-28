---
title: "ZIP, TAR, CAB and MSI Archives"
description: "Read, verify and safely extract ZIP, 7z, RAR, TAR, gzip, CAB and MSI files, and create ZIP, TAR and 7z archives, split or encrypted, in managed .NET."
order: 58
meta.seo_title: "Create and extract ZIP, TAR, CAB and MSI files in C#"
verified: 2026-12-27
---

`OfficeIMO.Archives` inspects ZIP and Microsoft Cabinet archives and ordinary Windows Installer (MSI) databases, reads complete verified members into memory and extracts payloads to disk. It also reads and extracts 7z, RAR 4, RAR 5, TAR, single compressed files, ISO 9660 disc images (including UDF file systems and El Torito boot images), Windows imaging files (WIM), RPM, Debian and macOS packages, creates ZIP, TAR, 7z, CAB, ar, cpio, ISO 9660 and single compressed files, and edits ZIP, TAR and 7z archives in place. Unencrypted ZIP, TAR and gzip output depends only on its input; WinZip AES encryption adds random salts, so encrypted ZIP bytes differ between runs. It is fully managed, needs no native archive tools and never runs installer actions, scripts or custom actions.

```shell
dotnet add package OfficeIMO.Archives
```

Targets .NET Standard 2.0, .NET 10 and .NET Framework 4.7.2.

## Inspect and read members

`ArchiveReader.Open` builds an ordinal-preserving inventory without decoding payloads. Reads then return complete, length-verified streams, checking every ZIP CRC and each CAB frame checksum that is present (zero-checksum CAB frames have nothing to check); a failed read returns nothing partial.

```csharp
using OfficeIMO.Archives;

using var reader = ArchiveReader.Open("AdministrativeTemplates.msi", new ArchiveReaderOptions {
    MaxInputBytes = 128L * 1024 * 1024,
    MaxEntryBytes = 16L * 1024 * 1024,
    MaxExpandedBytes = 256L * 1024 * 1024
});

var ordinals = reader.Entries
    .Where(entry => entry.CanRead && entry.AuthoredPath?.EndsWith(".admx", StringComparison.OrdinalIgnoreCase) == true)
    .Select(entry => entry.Ordinal).ToArray();

var plan = reader.PlanRead(ordinals);
Console.WriteLine($"Selected {plan.SelectedBytes} bytes, decoding {plan.DecodedBytes} bytes");

using var batch = reader.ReadMembers(ordinals, maxSelectedBytes: 64L * 1024 * 1024);
foreach (var member in batch.Members)
    Console.WriteLine($"{member.Entry.AuthoredPath}: {member.Content.Length} bytes");
```

Entries keep ZIP central-directory order, CAB file order or MSI File-table order. `OpenRead("docs/readme.txt")` reads one member by its path and `FindEntry` returns its entry or null. Duplicate names and MSI aliases stay separate and are selected by ordinal. `PlanRead` estimates cost without decoding, and `ReadMembers` decodes each selected cabinet folder once. `Verify()` returns `Verified`, `Unsupported` or `Invalid` per member, and `CopyTo` (or `CopyToAsync`) writes one verified member to a stream. `OpenRead` returns stored members of ar, ISO 9660, UDF, checksum-free cpio and uncompressed TAR archives (other than sparse TAR members) as seekable views of the archive, so their size is not limited by memory or `MaxTemporaryBytes`. It stages other members above 8 MiB in a private temporary file when `MaxTemporaryBytes` leaves room, and in memory otherwise. For input you trust, `UseTrustedInputLimits()` lifts the size, count and work limits while keeping path, checksum and link safety.

## Extract to disk

```csharp
using OfficeIMO.Archives;

var result = ArchiveReader.Extract("AdministrativeTemplates.msi", "extracted-templates",
    new ArchiveExtractionOptions {
        IncludeFile = path => path.EndsWith(".admx", StringComparison.OrdinalIgnoreCase)
                           || path.EndsWith(".adml", StringComparison.OrdinalIgnoreCase),
        MaxInputBytes = 128L * 1024 * 1024,
        MaxExpandedBytes = 256L * 1024 * 1024
    });

foreach (var file in result.Files)
    Console.WriteLine($"{file.RelativePath}: {file.Length} bytes");
```

The format is detected from bytes, not the file name, except for Brotli and LZMA (`.lzma`), which have no signature. Those need a file name that ends in `.br`, `.tar.br` or `.lzma`; for a stream, set `SourceName` on the options, as in `SourceName = "site.tar.br"`.

By default the destination must be absent or empty: files are written to a sibling staging directory, verified, then moved into place. Set `FileConflict` to `ArchiveExtractionConflict.Skip`, `Overwrite` or `OverwriteIfNewer` to merge into a folder that already has files; `OverwriteIfNewer` keeps your file unless the archived one is certainly newer. `result.SkippedFiles` lists the files that were kept. `Progress` reports each extracted file, and `ArchiveReader.ExtractAsync` reads a nonseekable stream asynchronously. Paths are checked for traversal, absolute paths, alternate data streams, reserved device names and case collisions before anything is written. A failure or cancellation removes staging output.

Archives from other systems can hold names your platform cannot, such as `Readme` beside `readme`, repeated names, or `aux.c` on Windows. Set `UnsupportedMembers` to `Skip` to leave them out or to `Rename` to extract them under a changed name, then read `result.AdjustedMembers` to see what happened to each one.

On Linux and macOS, `UnixPermissions` restores execute bits (`Execute`) or all read, write and execute bits (`All`); setuid, setgid and sticky bits are never applied. Archives with links are refused unless `Links` is `Skip` or `Create`. `Create` adds symbolic and hard links once the files are in place, and only when each target is relative and stays inside the destination without passing through another link.

## Read archive content in memory

```csharp
using OfficeIMO.Archives;

using var archive = ArchiveReader.Open("package.zip", new ArchiveReaderOptions {
    MaxEntryBytes = 8L * 1024 * 1024
});
var files = archive.ReadFiles(entry => entry.Path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
foreach (var file in files)
    Console.WriteLine($"{file.Entry.Path}: {file.Bytes.Length} bytes");
```

`ReadFiles` works for every format `ArchiveReader` opens, applies the same name, path and checksum rules as extraction and creates no files. `archive.Traverse()` selects members within traversal limits and reports ingestion warnings without decoding content.

## Create archives

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

ArchiveWriter.CreateFromDirectory("site", "site.tar.gz",
    options: new ArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail });

using (ArchiveWriter writer = ArchiveWriter.Create("report.zip", ArchiveFormat.Zip,
    new ZipArchiveWriterOptions { Timestamp = ArchiveTimestamp.FromSourceDateEpoch(), FileConflict = OfficeFileConflictPolicy.Fail })) {
    writer.Add(ArchiveWriteEntry.Directory("data"));
    writer.Add(ArchiveWriteEntry.File("data/summary.csv", () => File.OpenRead("summary.csv")));
    writer.Complete();
}
```

`ArchiveWriter.Create` writes ZIP, TAR (plain or compressed through the format, such as `ArchiveFormat.TarZstandard`), 7z, CAB, ar, cpio and ISO 9660, to a path or a stream. A path writer stages beside the target and publishes only when finished. It replaces an existing file unless the options set `FileConflict = OfficeFileConflictPolicy.Fail`; volumes never replace files. `MaxOutputBytes` stops an archive that grows past the size you set. `ArchiveFormat.FromFileName("site.tar.gz")` picks the format from a file name.

Each entry can carry a Unix mode, and `ArchiveWriteEntry.SymbolicLink` and `HardLink` add links: TAR stores both, while ZIP, 7z, cpio and ISO 9660 store symbolic links. `ArchiveWriteEntry.FromDirectory` can record a folder's permissions and store its symbolic links without following them. Set `Password` on `SevenZipArchiveWriterOptions` to encrypt 7z data with AES-256, and `EncryptHeader` to hide the file names too. `ZipArchiveWriterOptions.Password` encrypts ZIP files with AES-256; Windows Explorer cannot extract those, so `Encryption = ZipEncryptionMethod.WeakZipCrypto` writes the older ZIP encryption it opens. That encryption is weak and only for compatibility. 7z archives use LZMA2 unless you choose `Lzma` or `Stored`, and compress small files together in solid folders of up to 16 MiB; `SolidBlockSize` changes that size and `Solid = false` turns it off. Set `VolumeSize` on a path writer to split the output: a ZIP becomes a split ZIP (`name.z01`, `name.z02`, ..., `name.zip`) that ZIP tools open as one archive, and other formats become numbered slices (`name.001`, `name.002`, ...).

The same input gives the same bytes on Windows, macOS and Linux and on every target framework: Deflate uses a managed encoder rather than the platform's zlib, timestamps are fixed (or taken from `SOURCE_DATE_EPOCH`) unless you ask for the files' own dates, attributes are constant and folder entries are sorted. ZIP members use Deflate unless you choose Stored, bzip2, Zstandard or XZ, with UTF-8 names and ZIP64 only where sizes, offsets or counts need it. TAR uses ustar headers and adds pax records only for long or non-ASCII names, large sizes and out-of-range times. Names go through the same safety checks as extraction.

## Read TAR and gzip

```csharp
using OfficeIMO.Archives;

using var archive = ArchiveReader.Open("site.tar.gz");
Console.WriteLine(archive.Format); // Tar+GZip
foreach (ArchiveEntry entry in archive.Entries)
    Console.WriteLine($"{entry.Kind} {entry.Path} {entry.LinkTarget}");
var files = archive.ReadFiles();
ArchiveReader.Extract("site.tar.gz", "site-copy");
```

ustar, pax, GNU long names and base-256 numbers and v7 headers are read with every header checksum checked. Symbolic and hard links and device records are listed with their targets. Extraction creates links only when `Links` is `Create`, and fails on device records.

`ArchiveReader.Enumerate(stream)` reads an archive forward. A plain TAR stream is read as it arrives, one member at a time, so a TAR of any size streams in bounded memory; other formats are staged in private storage first. With `ReadZipForward`, a ZIP is read as it arrives too. Its members stay provisional until the directory at the end has been compared with them, so keep the files apart until the enumeration ends without an exception.

```csharp
using OfficeIMO.Archives;

using Stream input = File.OpenRead("site.tar");
foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(input)) {
    if (item.Entry.Kind != ArchiveEntryKind.File) continue;
    using Stream content = item.OpenRead(); // valid until the enumeration moves on
    Console.WriteLine($"{item.Entry.Path}: {item.Entry.Length} bytes");
}
```

## Compress and decompress single streams

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (var source = File.OpenRead("data.csv"))
    OfficeFile.Write("data.csv.gz", target => ArchiveCodec.Compress(source, target, ArchiveCompression.GZip,
        new ArchiveCompressionOptions { FileName = "data.csv" }), OfficeFileConflictPolicy.Fail);

using (var source = File.OpenRead("logs.xz")) {
    // The file appears only when everything was read, and an existing one is never replaced.
    OfficeFile.Write("logs", target => {
        ArchiveDecompressionResult result = ArchiveCodec.Decompress(source, target);
        Console.WriteLine($"{result.Method}: {result.Length} bytes");
    }, OfficeFileConflictPolicy.Fail);
}
```

`ArchiveCodec` writes gzip, bzip2, xz, lzip, LZ4, Zstandard and Brotli, and also reads LZMA-alone and Unix compress. `Decompress` detects the method from content and verifies every checksum the format carries; Brotli and LZMA-alone have no signature, so set `ArchiveDecompressionOptions.Method` for them. `CompressAsync`, `DecompressAsync` and `CreateCompressionStream` cover asynchronous and streaming use.

## Edit an archive in place

```csharp
using OfficeIMO.Archives;

ArchiveEditor.Update("bundle.zip", edits => {
    edits.Rename(edits.Names.ToList().IndexOf("old-name.txt"), "notes.txt");
    edits.Add(ArchiveWriteEntry.File("manifest.txt", File.ReadAllBytes("manifest.txt")));
});
```

`ArchiveEditor.Update` adds, removes, renames and replaces members of a ZIP, TAR (plain or compressed) or 7z file. The result is built beside the archive and replaces it only if the original has not changed meanwhile. ZIP keeps the compressed bytes of unchanged members; TAR and 7z are rewritten in the same format. A TAR keeps its symbolic and hard links but not file owners. Renaming or removing a file that a kept hard link points to fails and leaves the archive unchanged. Archives with other special files, 7z archives with links and encrypted 7z archives are refused.

## Read documents inside large archives

`OfficeIMO.Reader.Archives` reads the documents inside an archive for search and ingestion, and extracts nothing to disk. ZIP, 7z, RAR, TAR and ISO files given as a path are read in place without a copy; CAB and MSI files are read into memory. The Reader lists the archive, applies its limits to that list and decodes only the selected members: one at a time for ZIP, TAR, ISO and single compressed files, and all selected members together for 7z, CAB, MSI and solid RAR groups. Compressed TAR streams are decoded to a private temporary file once the decoded TAR passes 8 MiB, and stream inputs are snapshotted (in memory up to 64 MiB when the stream reports its length, otherwise a private temporary file), so pass a path for large archives.

By default an archive above 512 MiB is refused before it is read. A member above 128 MiB is skipped with a warning and the rest are read; once the selected members reach 512 MiB, a ZIP stops with a warning and any other archive ends the read. 7z, CAB and MSI check those member limits per folder while listing, so there a member over the limit ends the read. Each read also has a cumulative operation budget (1 GiB of input, 1 GiB selected, 2 GiB decoded, 4 GiB of decompression work, where a ZIP member costs its compressed bytes plus twice its decoded bytes), and exhausting it ends the read with `OfficeLimitExceededException`. To read a 1 GB ZIP, raise all three for archives you trust:

```csharp
using OfficeIMO.Archives;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Archives;

const long GiB = 1024L * 1024 * 1024;
var reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers(new ReaderAllOptions {
        Archives = new ReaderArchiveOptions {
            MaxInputBytes = 2 * GiB,
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits {
                MaxInputBytes = 2 * GiB, MaxSelectedBytes = 4 * GiB, MaxExpandedBytes = 4 * GiB, MaxDecompressionWorkBytes = 12 * GiB
            }),
            Traversal = new ArchiveTraversalOptions { MaxEntryBytes = 512L * 1024 * 1024, MaxExpandedBytes = 4 * GiB }
        }
    })
    .Build();
foreach (ReaderChunk chunk in reader.Enumerate("exports.zip"))
    Console.WriteLine($"{chunk.Location.Path}: {chunk.Text.Length} characters");
```

```powershell
$limits = [OfficeIMO.Archives.ArchiveOperationLimits]@{ MaxInputBytes = 2GB; MaxSelectedBytes = 4GB; MaxExpandedBytes = 4GB; MaxDecompressionWorkBytes = 12GB }
$traversal = [OfficeIMO.Archives.ArchiveTraversalOptions]@{ MaxEntryBytes = 512MB; MaxExpandedBytes = 4GB }
$archive = [OfficeIMO.Reader.Archives.ReaderArchiveOptions]@{ MaxInputBytes = 2GB; OperationBudget = [OfficeIMO.Archives.ArchiveOperationBudget]::new($limits); Traversal = $traversal }
Read-OfficeDocument ./exports.zip -Options $archive -As Text
```

A budget you pass keeps counting across every read that uses it, so create a new one for each large read. The [archive handler guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.Archives/README.md#large-archives) lists every limit and its default.

## What it covers

| Container | Supported profile |
|---|---|
| ZIP | Single-disk archives with stored, Shrink, Reduce, Implode, Deflate, Deflate64, bzip2, LZMA, Zstandard, XZ or PPMd members, ZIP64 and UTF-8 names. Members of every method can use ZipCrypto or WinZip AES when `Password` is set. Unmarked names are read as UTF-8 when valid; other code pages need `ZipLegacyCodePage` to extract |
| 7z | Copy, LZMA, LZMA2 and PPMd, optionally followed by Delta, BCJ, ARM or ARM64 filters; BCJ2; BZip2, Deflate and Deflate64 in simple folders; AES-encrypted payloads and headers, read and written; PPMd is read-only; solid folders and split volumes. `ArchiveReader.Open` lists the file table and `ReadFiles` returns complete verified files. |
| RAR 5 | Stored files and version-0 compression methods 1–5, including solid groups and ordered split volumes, with CRC-32 or BLAKE2sp. Compressed members need a known unpacked size and a dictionary of at most 64 MiB, or more with `MaxWindowBytes`. `ArchiveReader.Open` lists entries and the archive comment, and `ReadFiles` returns verified data. Pass the paths in volume order to `ArchiveReader.Extract` for extraction. |
| RAR 4 and older | Stored and version-29 members, LZ and PPMd, with windows up to 4 MiB and RAR's standard filters, including solid groups and volume sets, with Unicode names, AES-128 encryption, archive comments, symbolic links and self-extracting files. Members of older RAR versions and older ciphers are unsupported. |
| CAB | Cabinets with Store, MSZIP and LZX compression, and cabinet sets when you pass every volume in order |
| TAR | ustar, pax, GNU and v7 headers, plain or compressed with gzip, bzip2, xz, lzip, LZ4, Zstandard, Unix compress or Brotli ([needs its file name](#extract-to-disk)); regular files and directories are extracted, links are created on request, devices are listed only. Names that are not UTF-8 need an explicit `TarLegacyCodePage` |
| Single compressed files | gzip, bzip2, xz, lzip, LZ4, Zstandard, LZMA, Unix compress and Brotli; LZMA and Brotli [need their file name](#extract-to-disk) |
| MSI | Ordinary installer databases with Directory, Component, File and Media tables and embedded cabinets; raw storage streams are listed |
| ISO 9660, WIM, RPM, Debian packages, XAR, macOS packages, cpio, ar | Read and extracted; ISO 9660, cpio and ar are also written. WIM files with LZMS compression are unsupported |

Every operation is bounded: input size, entry count, per-member and aggregate expansion, decompression work, MSI metadata and path length and depth. Pass one `ArchiveOperationBudget` to related operations, and `CreateNested()` to child containers, to share those limits. Quota failures throw `OfficeLimitExceededException` with the exact limit name; malformed content throws `OfficeInvalidFileException`. Set `MaxCompressionRatio` to also reject reads that expand beyond that multiple of the compressed bytes.

## Limits

The support matrix starts with the [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#known-gaps). The main ones:

- PKWARE strong encryption and other compression methods are rejected. Prepended self-extracting stubs are rejected unless you allow a passive prefix with `MaxPrefixBytes`. Ambiguous ZIP layouts fail rather than being guessed.
- CAB Quantum compression, embedded MSI cabinet sets and writing spanning cabinets are not supported. Cabinet sets are read when you supply every volume in order.
- Multi-volume TAR members are rejected; GNU sparse members are read. Sparse members cannot be read forward with `ArchiveReader.Enumerate`.
- Encrypted BCJ2 folders, other 7z filter graphs and 7z anti-items are unsupported. RAR5 compression outside version-0 methods 1–5 is not supported, and large-window Brotli is rejected. The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md) lists the legacy RAR, encrypted RAR5, XZ and Zstandard profiles.
- External MSI cabinets and loose source files are listed with diagnostics but never opened. Transforms, patches, features, conditions and properties are not evaluated, so extraction shows the authored layout rather than a simulated installation.
- CAB checksums and ZIP CRC-32 detect corruption; they do not prove authenticity.
- Limits bound logical data, not process peak memory.

To compare libraries or move existing code, see [OfficeIMO.Archives vs SharpCompress, SharpZipLib](/comparisons/officeimo-archives-vs-sharpcompress-sharpziplib/).

See the [OfficeIMO.Archives README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/README.md) and the [OfficeIMO.Archives support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md).
