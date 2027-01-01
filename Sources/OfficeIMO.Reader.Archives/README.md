# OfficeIMO.Reader.Archives - archive reader adapter

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Reader.Archives)](https://www.nuget.org/packages/OfficeIMO.Reader.Archives)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Reader.Archives?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Reader.Archives)

`OfficeIMO.Reader.Archives` reads documents inside archives for `OfficeIMO.Reader.Core`: ZIP, 7z, RAR5, legacy RAR, Microsoft Cabinet, RPM, XAR including macOS installer package containers, ar including Debian package containers, cpio, ISO 9660, WIM, plain or compressed TAR, single compressed files and, on request, Windows Installer packages. Archives nested inside archives are read through the same path and limits. It replaces `OfficeIMO.Reader.Zip`.

## Install

```powershell
dotnet add package OfficeIMO.Reader.Archives
```

## Register

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Archives;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddArchiveHandler(new ReaderArchiveOptions {
        Traversal = new ArchiveTraversalOptions {
            MaxSelectedEntryCount = 1000,
            MaxPathDepth = 8,
            MaxExpandedBytes = 100L * 1024L * 1024L
        },
        MaxEntryCount = 5000
    })
    .Build();
```

## Examples

### Read supported files inside an archive

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Csv;
using OfficeIMO.Reader.Json;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Archives;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddCsvHandler()
    .AddJsonHandler()
    .AddArchiveHandler(new ReaderArchiveOptions {
        Traversal = new ArchiveTraversalOptions {
            MaxSelectedEntryCount = 500,
            MaxExpandedBytes = 200L * 1024L * 1024L
        },
        ReadNestedArchives = true,
        MaxNestedDepth = 2
    })
    .Build();

foreach (var chunk in reader.Enumerate("evidence.zip", new ReaderOptions {
    MaxInputBytes = 200L * 1024L * 1024L
})) {
    Console.WriteLine($"{chunk.Kind}: {chunk.Location.Path}");
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
```

### Surface archive warnings

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Archives;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddArchiveHandler(new ReaderArchiveOptions {
        Traversal = new ArchiveTraversalOptions {
            MaxSelectedEntryCount = 100,
            MaxCompressionRatio = 50,
            MaxEntryBytes = 10L * 1024L * 1024L
        },
        ReadNestedArchives = false
    })
    .Build();

var chunks = reader.Enumerate("upload.zip").ToList();
foreach (string warning in chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>())) {
    Console.WriteLine(warning);
}
```

## What it reads

| Input | Registered extensions | Notes |
| --- | --- | --- |
| ZIP | `.zip` | Traversal warnings, duplicate names kept apart, verified members |
| 7z | `.7z` | Members are listed first; only wanted members within the limits are decoded, once per solid folder |
| RAR5 | `.rar` | Single-volume stored and [supported version-0 compressed members](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#rar5-reading), including solid groups. Required predecessors are verified even when only later documents are selected. Unsupported members produce diagnostics. |
| Legacy RAR | `.rar` | Single-volume [stored and version-29 LZ members](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#legacy-rar-reading), also when encrypted with AES-128. Unsupported members produce diagnostics. |
| Microsoft Cabinet | `.cab` | Stored, MSZIP and LZX folders |
| TAR | `.tar`, `.tgz`, `.tzst`, `.txz`, `.tlz`, `.tar.Z`, `.taz` | Plain or compressed with gzip, Zstandard, xz, lzip or Unix compress, detected from content |
| Brotli | `.br` (including `.tar.br`) | A `.br` contains one file named without the suffix. A `.tar.br` contains a TAR archive. |
| Unix compress | `.Z` | One file or a TAR archive, classified from decoded content |
| Single compressed file | `.gz`, `.zst`, `.xz`, `.lz` | gzip uses its stored name; the others are named after the input without the suffix |
| Windows Installer | `.msi` | Only with `ReaderArchiveOptions.ReadInstallerPackages`; members are named by their installed path |

Once a source reaches this handler, most formats are detected from content. Brotli has no signature and is selected by the source name. An archive named as a different document type reaches the handler only with `ReaderOptions.DetectionMode = PreferContent`, or when its name promises text, such as `.txt`. With the OneNote handler registered, OneNote packages named `.cab` are routed to it at the top level and inside archives.

- `ReadDocument` reports members skipped because of unsupported names or content as `unsupported-content` diagnostics at their virtual paths, subject to `MaxDiagnostics`. Existing enumeration warnings still report issues such as skipped entries at a traversal limit. Set `DetectionMode = ReaderDetectionMode.PreferContent` to admit unknown filenames for verified reads and bounded content detection. Without it, members with unknown filenames, such as `README`, are recognized by their content, the smallest first and up to 32 MiB together, as far as the named documents leave room in every limit. These members count against the same traversal and decoded-byte limits as other candidates.
- Path and stream dispatch, including non-seekable stream support. Paths are read in place.
- Nested archives of every kind above, including `.msi` when installer reading is on, are read with `ReadNestedArchives`, `MaxNestedDepth` and `MaxNestedArchiveBytes`, and draw on the same cumulative budget. A nested archive that is too deep, too large or damaged becomes a warning, and the rest of its parent is still read. So does any other member over a limit of its own format.

Only selected file candidates are materialized. A compound extension registered by a format handler, such as `.fb2.zip`, uses that handler. `MaxSelectedEntryCount` limits selected file candidates, and `MaxPathDepth` skips deep member paths with a warning. `DeterministicOrder` applies ordinal path order before the cap. Set it to false to select in source order. Unsafe paths that reach selection produce per-entry warnings. Malformed container metadata can end the read before selection.

The adapter checks the archive size and its physical entry count before opening top-level or nested archives. A top-level archive above either limit fails before its metadata is read; a nested archive is skipped with a warning. [Large archives](#large-archives) covers memory, temporary storage and every limit.

## Large archives

Nothing is extracted to disk. ZIP, 7z, RAR, TAR and ISO files given as a path are read where they are, without a copy; CAB and MSI files are read into memory.

**What is read and when.** A path input is opened read-only, with sharing so other programs can keep using the file. The Reader lists the archive first (the ZIP central directory, 7z header, RAR and TAR headers, ISO directories, CAB folders), applies the limits below to that list, and decodes only the selected members as you enumerate the results. ZIP, TAR, ISO, single compressed files and RAR members outside solid groups are decoded one at a time. 7z, CAB, MSI and solid RAR groups decode all of their selected members before the first document is returned and hold them in memory together. If the file's length or last-write time changes during the read, the read fails with an `IOException` instead of mixing old and new bytes.

**What is in memory and what goes to temporary storage.**

| Data | Where it is held |
| --- | --- |
| A ZIP, 7z, RAR, TAR or ISO file given as a path | Read in place, never copied |
| A CAB or MSI file | The whole file, in memory |
| A stream input | Copied once into a private snapshot so every check sees the same bytes, deleted when the read ends. A seekable stream of up to 64 MiB is copied in memory; a larger one goes to a private temporary file. A stream that cannot report its length is copied in memory only when the input limit is 64 MiB or less, and otherwise goes to a temporary file from the start. Pass a path for large archives to avoid the copy. |
| `.tar.gz`, `.tar.zst`, `.tar.xz`, `.tar.br`, `.tar.lz`, `.tar.bz2`, `.tar.Z` | The decoded TAR stream: in memory up to 8 MiB of decoded bytes, then a private temporary file, so a small compressed file can still need temporary storage |
| A selected member of a ZIP, TAR, ISO, single compressed file or non-solid RAR | Its decoded bytes, in memory, released once its handler has read it |
| Selected members of a 7z, CAB, MSI or solid RAR group | All of them, in memory together, up to `MaxExpandedBytes` |
| A nested archive | In memory, bounded by `MaxNestedArchiveBytes` |

Temporary files are created with private permissions and removed when enumeration completes, fails, is cancelled or is disposed early. Limits bound logical bytes, not process peak memory: a handler can need more memory than the member it reads.

**Limits.** Archive input and nested settings are on `ReaderArchiveOptions`; member selection is on `ArchiveTraversalOptions`. Set `ReaderArchiveOptions.Traversal` before passing the options to `AddArchiveHandler` or assigning them to `ReaderAllOptions.Archives`.

| Limit | Default | At the limit |
| --- | --- | --- |
| `ReaderArchiveOptions.MaxInputBytes` | 512 MiB | Top level: `IOException` before anything is read. `ReaderOptions.MaxInputBytes`, when set, lowers it. |
| `ReaderArchiveOptions.MaxEntryCount` | 200,000 physical entries | Top level: the read fails before metadata is loaded. Nested: that archive is skipped with a warning. |
| `ArchiveTraversalOptions.MaxSelectedEntryCount` | 200,000 | Selection stops with a warning chunk; later members are not read |
| `ArchiveTraversalOptions.MaxEntryBytes` | 128 MiB | That member is skipped with a warning chunk and the rest are read |
| `ArchiveTraversalOptions.MaxExpandedBytes` | 512 MiB of selected members | Counts only the members that pass selection. ZIP: selection stops with a warning chunk and later members are not read. Other formats: a top-level archive ends the read with `OfficeLimitExceededException`, and a nested one is skipped with a warning. |
| `ArchiveTraversalOptions.MaxCompressionRatio` | 300 | ZIP only: that member is skipped with a warning chunk and the rest are read. Other formats do not check it; the decompression work budget bounds them. |
| `ArchiveTraversalOptions.MaxPathDepth` | 16 | That member is skipped with a warning chunk and the rest are read |
| `ArchiveTraversalOptions.MaxDiagnostics` | 256 | Later warnings are summarized in one chunk |
| `ReaderArchiveOptions.MaxNestedDepth` | 2 | Deeper archives are skipped with a warning chunk |
| `ReaderArchiveOptions.MaxNestedArchiveBytes` | 64 MiB | That nested archive is skipped with a warning chunk |
| `ReaderOptions.MaxInputBytes` | not set | Members larger than it are skipped with a warning chunk |
| `ReaderArchiveOptions.OperationBudget` | a new budget per read: 1 GiB of archive input, 1 GiB of selected members, 2 GiB decoded, 4 GiB of decompression work, nesting depth 8. Archives inside an email or document of the archive draw on it too. | The read ends with `OfficeLimitExceededException` |

7z, CAB and MSI decode whole folders, so they also check `MaxEntryBytes` when the archive is listed: a member over the limit ends the read with `OfficeLimitExceededException` instead of being skipped. Decompression work is charged per format; a ZIP member costs its compressed bytes plus twice its decoded bytes. A member larger than 2 GiB is always skipped with a warning, because members are decoded into memory. Set `MaxEntryBytes`, `MaxExpandedBytes` or `MaxCompressionRatio` to `null` to remove that limit, and raise limits only for archives you trust.

To raise the operation budget, pass `new ArchiveOperationBudget(new ArchiveOperationLimits { ... })` as `OperationBudget`. A budget you pass is shared by every read through that reader and is never reset, so give each large read, or each batch, its own reader.

### Example: a 1 GB ZIP

With the defaults, a 1 GB ZIP is refused before anything is read, because it is above the 512 MiB input limit. To read it, raise the input limit, the member limits and the operation budget together:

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
                MaxInputBytes = 2 * GiB,
                MaxSelectedBytes = 4 * GiB,
                MaxExpandedBytes = 4 * GiB,
                MaxDecompressionWorkBytes = 12 * GiB
            }),
            Traversal = new ArchiveTraversalOptions {
                MaxEntryBytes = 512L * 1024 * 1024,
                MaxExpandedBytes = 4 * GiB
            }
        }
    })
    .Build();

foreach (ReaderChunk chunk in reader.Enumerate("exports.zip")) {
    if (chunk.Warnings is { Count: > 0 }) Console.WriteLine($"{chunk.Location.Path}: {string.Join("; ", chunk.Warnings)}");
    else Console.WriteLine($"{chunk.Location.Path}: {chunk.Text.Length} characters");
}
```

The ZIP is read in place. Each selected member up to 512 MiB is decoded into memory in turn and read. A larger member is skipped with a warning chunk and the rest are read; selection stops with a warning once the selected members reach 4 GiB. The decompression work allowance covers 4 GiB decoded twice plus the compressed input.

In PowerShell, pass the same option objects to `Read-OfficeDocument`:

```powershell
$limits = [OfficeIMO.Archives.ArchiveOperationLimits]@{ MaxInputBytes = 2GB; MaxSelectedBytes = 4GB; MaxExpandedBytes = 4GB; MaxDecompressionWorkBytes = 12GB }
$archive = [OfficeIMO.Reader.Archives.ReaderArchiveOptions]@{ MaxInputBytes = 2GB; OperationBudget = [OfficeIMO.Archives.ArchiveOperationBudget]::new($limits) }
$traversal = [OfficeIMO.Archives.ArchiveTraversalOptions]@{ MaxEntryBytes = 512MB; MaxExpandedBytes = 4GB }
Read-OfficeDocument ./exports.zip -Options $archive, $traversal -As Text
```

Create a new `$archive` for each large read, because its budget keeps counting across reads.

## Boundaries

- Reader adapter configuration belongs here.
- Archive parsing, verification and traversal policy belong in `OfficeIMO.Archives`.
- Shared extraction contracts belong in `OfficeIMO.Reader.Core`.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`.
- License: MIT.

## Dependency footprint

- **External:** None beyond platform compression APIs.
- **OfficeIMO:** `OfficeIMO.Reader.Core` and `OfficeIMO.Archives` own safe traversal, nested-archive limits, extraction projection, and warnings.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

## Verified payloads and cumulative archive limits

Reader opens ZIP inventory through `OfficeIMO.Archives` and dispatches a member only after complete length, exact Deflate framing and CRC checks pass. Corrupt ordinary or nested members produce warnings instead of document content. Archive quota exhaustion is translated to the terminal `OfficeLimitExceededException` with its native exception preserved; it is not downgraded to a parse warning.

When `ReaderArchiveOptions.OperationBudget` is null, each read creates a new cumulative archive budget shared with nested archives. A budget supplied when registering `AddArchiveHandler` is shared by every read through the built reader and is not reset between reads. Use that shared instance to apply explicit tree limits or coordinate related archive operations. The existing Reader document/chunk budgets continue to apply. Pass `ZipLegacyCodePage` only when the producer's encoding is known; strict ASCII/flagged-UTF-8 admission is the default, and UTF-8 declarations take precedence.
