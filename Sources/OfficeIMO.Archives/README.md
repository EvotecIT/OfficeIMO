# OfficeIMO.Archives

OfficeIMO.Archives inventories, verifies, reads and extracts ZIP, 7z, RAR 5, RAR 4, CAB, ordinary MSI, RPM, Debian packages, XAR, macOS installer packages, ar, cpio, ISO 9660 (including UDF and El Torito boot images), Windows imaging files (WIM) and TAR. It reads gzip, Zstandard, xz, lzip, LZ4, bzip2, Unix compress and Brotli as standalone files or TAR wrappers. It also reads standalone LZMA (.lzma) and LZMA files within ZIP archives. It creates deterministic ZIP, Copy, LZMA or LZMA2 7z, MSZIP or LZX CAB, ar, cpio, ISO 9660, TAR, gzip, Zstandard, xz, lzip, LZ4, bzip2 and Brotli files, including .tar.gz, .tar.zst, .tar.xz, .tar.lz, .tar.lz4, .tar.bz2 and .tar.br. It also writes WinZip AES-256 ZIP members and 7z AES-256 archives, updates ZIP archives while preserving retained compressed payloads, and rewrites TAR and 7z archives with added, removed, renamed or replaced members. MSI operations inspect and extract payloads without executing installer actions.

## Install

```powershell
dotnet add package OfficeIMO.Archives
```

Coming from SharpCompress, SharpZipLib or `System.IO.Compression`? The [switching guide](https://officeimo.com/comparisons/officeimo-archives-vs-sharpcompress-sharpziplib/) compares formats and behavior and maps the common calls. The support matrix starts with the [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#known-gaps).

## Inspect and read a member without extraction

Open an archive with `ArchiveReader.Open` (or `ArchiveReader.OpenAsync` for a stream) and select entries by source ordinal. The same `PlanRead`, `OpenRead`, `ReadMembers`, `Verify` and `CopyTo` operations cover the supported containers. Plain TAR inventory checks headers and member boundaries. Compressed TAR and standalone wrappers decode and validate the stream into bounded private storage before inventory. 7z may decode an encoded file table.

`Verify` reports the checks established for each member in `IntegrityChecks`. Plain TAR has structural verification. ZIP CRC, WinZip AES authentication and the available checksums of other formats are reported according to the source. See the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md).

```csharp
using OfficeIMO.Archives;
using System.Linq;

using var reader = ArchiveReader.Open("AdministrativeTemplates.msi",
    new ArchiveReaderOptions {
        MaxInputBytes = 128L * 1024 * 1024,
        MaxEntryBytes = 16L * 1024 * 1024,
        MaxExpandedBytes = 256L * 1024 * 1024
    });

foreach (var entry in reader.Entries) {
    Console.WriteLine($"{entry.Ordinal}: {entry.RawName}, {entry.Length} bytes, {entry.Compression}");
    if (!entry.CanRead) {
        Console.WriteLine(entry.Diagnostic?.Message);
        continue;
    }
}

var ordinals = reader.Entries
    .Where(entry => entry.CanRead && entry.AuthoredPath?.EndsWith(".admx", StringComparison.OrdinalIgnoreCase) == true)
    .Select(entry => entry.Ordinal).ToArray();
var plan = reader.PlanRead(ordinals);
Console.WriteLine($"Selected: {plan.SelectedBytes} bytes; decoding: {plan.DecodedBytes} bytes; work: {plan.DecompressionWorkBytes}");
using var batch = reader.ReadMembers(ordinals, maxSelectedBytes: 64L * 1024 * 1024);
foreach (var member in batch.Members) {
    // Each stream contains a complete length-validated member for parsing or hashing.
    Console.WriteLine($"Read {member.Content.Length} bytes from {member.Entry.AuthoredPath}");
}
```

`Entries` preserves ZIP central-directory order, CAB CFFILE order or MSI File-table row order. ZIP entries retain raw decoded paths, compressed lengths, compression methods, directory flags and modification times. ZIP, CAB and old RAR files store the local time of the computer that wrote them, which is read in this computer's time zone; a ZIP member that also stores its UTC time uses that. `RawName` retains the ZIP/CAB member name or MSI File identifier. MSI entries also retain the unmodified `FileName` field, File sequence, Media cabinet reference and assembled authored target path. Aliases and duplicate CAB names stay separate and are selected by ordinal. Reading preserves names such as traversal paths because it never uses member names to write files. The filesystem safety checks below apply to extraction.

ZIP, plain TAR, CAB, MSI, 7z, RAR5, ar, cpio, ISO 9660 and WIM inventory checks structure and declared member bounds without decoding file payloads. For compressed TAR and standalone wrappers, inventory decodes the stream and checks the wrapper's available checksums. `CanRead` means the declared source and compression are supported. `OpenRead` checks member length and applicable integrity before returning a read-only stream. CAB/MSI reads also check the complete containing folder. `FolderFrameCount` and `FolderChecksumFrameCount` describe that folder and its nonzero checksum declarations. A successful read checks those nonzero frame checksums. A caller can hash the complete returned stream.

`ReadMembers(ordinals, maxSelectedBytes, storage, cancellationToken)` reads selected members together. It decodes each selected cabinet folder once, including its gaps and unselected siblings, and preserves the requested ordinal order. The selected payload byte sum, distinct ordinals, supported sources and remaining expansion allowance are checked before decoding. Duplicate names and aliases retain their separate inventory identities; repeating the same ordinal in a request is an error. A corruption, cancellation or work-limit failure returns no batch or partial member. With the default `ArchiveMemberStorage.Memory`, each call retains its complete selected payloads in memory under the explicit `maxSelectedBytes` bound. `SelectedBytes`, `DecodedBytes` and `DecompressionWorkBytes` report retained payload, complete folder expansion and charged frame-processing work respectively. These limits bound parser buffers and retained payloads; they do not establish a hard process peak-memory limit.

`PlanRead(ordinals, cancellationToken)` estimates one grouped read from the inventory. It reports selected bytes, complete decoded bytes, compressed payload bytes, processing-work units and distinct CAB folder/frame counts. A shared folder counts once, including unselected siblings and gaps; separate `OpenRead` calls repeat that cost. `OpenRead` stages a member above 8 MiB in a private temporary file when `MaxTemporaryBytes` leaves room for it, and in memory otherwise. ZIP members are independent. Planning preserves request order and rejects duplicate, out-of-range or unsupported selections. It does not decode, verify checksums, charge budgets or reserve future capacity. The detached result remains usable after disposal; actual reads still enforce their current allowances. Compressed payload totals exclude headers and are not an I/O or memory estimate.

CAB folders decode frame by frame. Store uses the input frame directly, MSZIP retains at most 32 KiB of dictionary history, and LZX retains its configured window (up to 2 MiB) plus a reusable output frame. Small LZX folders use a smaller history buffer. Selected complete member arrays and frame metadata coexist with the bounded input snapshot. Every frame of a selected folder is still verified before any member or batch is returned, including frames after the last selected byte. No lazy or partially verified stream is exposed.

External Media cabinet references and loose MSI source rows remain visible with `MSI_EXTERNAL_CABINET` or `MSI_LOOSE_SOURCE` diagnostics. Their paths and URLs are never opened. Unsupported CAB compression, including Quantum or unsupported LZX parameters, remains visible with a per-member diagnostic. Cabinet sets, continued records, unsupported name encodings and unsupported MSI metadata profiles still fail explicitly.

For MSI, `StorageStreams` exposes exact raw compound names and declared sizes, including metadata, Binary content and embedded cabinets. `OpenStorageStream(ordinal)` reads a complete inert raw stream under the same per-member and cumulative byte limits. It does not decode an embedded cabinet or interpret Binary content. Encoded MSI compound names remain encoded in this raw inventory.

Opening snapshots a bounded readable input. Stream-backed input above 64 MiB spills to private temporary storage. Smaller snapshots remain in memory. CAB/MSI inputs and complete selected members retain managed-array limits; decoded folder expansion is not retained as a whole. For seekable streams it reads from the beginning, restores the caller's position on success or failure, and leaves the source open. Nonseekable streams are consumed from their current position through EOF under the same input limit and are left open. Subsequent reads use the immutable snapshot and their own cancellation tokens. Dispose the reader to release its input and indexes; already returned streams remain caller-owned and usable. Calls on one reader are serialized. The caller also owns memory held by returned streams. `ReadFiles` and `ReadMembers` can hand out members of TAR archives and uncompressed ZIP members as parts of one shared buffer when the selection makes up at least half of it; copy the bytes of a file that should outlive the others.

Dispose a returned batch to close all its member streams and release its member collection. Its streams remain usable after the reader is disposed and may also be closed individually. Captured inventory records and batch byte/work totals remain available after disposal. Reading the same folder in another batch consumes expansion and work again; there is no retained decoded-folder cache.

`ArchiveReaderOptions` bounds input, entries, cabinets, individual member bytes, declared aggregate expansion, MSI metadata, table rows, string-pool entries, path structure and CAB directory records. `MaxDirectoryRecords` defaults to 1,000,000 and covers CAB folder, file and CFDATA records across all inventoried cabinets; MSI compound storage additionally retains its 65,536-slot and 32,768-stream bounds. Inventory checks file-byte and folder-byte sums separately against `MaxExpandedBytes`. Subsequent reads share a fresh cumulative expansion allowance of that size and one `MaxDecompressionWorkBytes` allowance. Each `OpenRead` charges its entire folder again; each batch charges each selected folder once, including gaps and sibling files. Raw storage reads charge their complete stream length. Failed attempted decodes retain their folder charge, while pre-canceled or preflight-rejected reads do not consume bytes. `reader.ResourceUsage.ExpandedBytes` reports that cumulative charge; `reader.ResourceUsage.DecompressionWorkBytes` reports frame work actually charged, including attempts that fail after charging. Compressed wrappers can use private decoding storage during inventory.

To read one member, use its path:

```csharp
using OfficeIMO.Archives;

using var package = ArchiveReader.Open("package.zip");
using Stream readme = package.OpenRead("docs/readme.txt");
ArchiveEntry? license = package.FindEntry("LICENSE");
```

`FindEntry` returns null when the archive has no such member, and `OpenRead` throws `FileNotFoundException`. Paths are the ones in `ArchiveEntry.Path`: `\` counts as `/`, a leading `./` is ignored, and upper and lower case differ. When several members have the same path both methods throw, so pick one from `Entries` and use its `Ordinal`.

## Extract policy files

```csharp
using OfficeIMO.Archives;

var result = ArchiveReader.Extract(
    "AdministrativeTemplates.msi",
    "extracted-templates",
    new ArchiveExtractionOptions {
        IncludeFile = path => path.EndsWith(".admx", StringComparison.OrdinalIgnoreCase)
                           || path.EndsWith(".adml", StringComparison.OrdinalIgnoreCase),
        MaxInputBytes = 128L * 1024 * 1024,
        MaxExpandedBytes = 256L * 1024 * 1024
    });

foreach (var file in result.Files)
    Console.WriteLine($"{file.RelativePath}: {file.Length} bytes");
```

`ArchiveReader.ExtractAsync` takes a stream and reads a nonseekable source asynchronously into private staging before extraction. Set `Progress` to an `IProgress<ArchiveProgress>` to receive the running file count and byte total after each extracted file.

`AllowedFormats` restricts the detected format. A null allow-list permits every supported format. A gzip, Zstandard, xz, lzip, LZ4, bzip2 or Unix compress wrapper is declined before decoding when both the standalone and corresponding TAR formats are disallowed. Otherwise its content is decoded once within the caller's limits, and the classified format is checked before publication. A `.lzma` input uses `ArchiveFormat.LzmaAlone`. A `.br` source name selects one file. A `.tar.br` source name requires a TAR archive.

By default (`FileConflict = ArchiveExtractionConflict.Fail`) the destination must be absent or empty. Member paths are checked before files are written. Extraction writes selected files into a fresh sibling staging directory, verifies complete lengths, applicable checksums and MSI alias equality, then moves the completed directory into place. A failure or cancellation removes staging and alias-comparison files and preserves an occupied destination.

To merge into a folder that already holds files, set `FileConflict` to `Skip` (keep existing files), `Overwrite` (replace them) or `OverwriteIfNewer` (replace a file only when the archived one is newer: a file is kept when the member has no stored time, or when the two-second precision or a daylight saving change leaves doubt; a time without a zone is taken as this computer's local time). `ArchiveExtractionResult.SkippedFiles` lists the files that were kept.

An archive made on another system can hold names the destination cannot: `Readme` beside `readme`, the same name twice, `aux.c` or `a:b` on Windows, or device records. Such an archive fails by default. Set `UnsupportedMembers` to `ArchiveUnsupportedMember.Skip` to leave those members out, or to `Rename` to extract them as `readme (2)`, `aux_.c` or `a_b`. `ArchiveExtractionResult.AdjustedMembers` lists each one with its new path and the reason. Members that `IncludeFile` excludes do not take part. Absolute paths and paths with `..` always fail.

Results preserve filename case and use forward slashes. MSI directory and file names use their Windows-installed spelling: trailing ASCII spaces and dots are removed before validation, selection and collision checks. A directory authored as `.` still means its parent; names that normalize entirely away are rejected. Authored long names are limited to 255 characters, short/long pairs to 511, and target/source directory definitions to 1,023 before splitting or trimming, including when the MSI schema permits unbounded strings.

MSI files that share a normalized target or differ only by ASCII letter case in the final filename are coalesced when every payload has the same declared length and identical bytes. Their normalized parent directory spelling must match exactly. The output uses the ordinal-smallest normalized path in the complete alias group, independently of member or cabinet order, and reports that logical file once. Conflicting bytes, directory-case differences and Unicode-normalization collisions fail the entire extraction. Ordinary CAB member collisions remain errors and CAB names retain strict portable-segment validation.

MSI results describe the target layout with installed name spelling; standard Windows folder properties and installation conditions are not evaluated. For example, a package may expose `PFiles/Product/Templates/en-US/Example.adml`. The caller chooses any application-specific root or layout after extraction. MSI source compression follows the Word Count Summary property and each File row's compressed or noncompressed override. Loose source files remain unsupported, including when excluded by the caller.

Required MSI tables may contain additional persistent columns; extraction projects the required fields while accounting for the complete row layout. Each call opens one container and normally uses its bytes to detect the format. A final `.lzma` suffix on the source path or name selects [LZMA-alone](#read-lzma-alone-and-zip-lzma) before byte detection. A nested archive remains a file in that result. The caller owns any deliberate nesting and overall collection limits. Use `Traverse` on an open reader for metadata selection and `ArchiveReader.Extract` when members must be written to disk.

ZIP extraction accepts single-disk archives with stored, Shrink (method 1), Reduce (methods 2–5), Implode (method 6), Deflate (method 8), Deflate64 (method 9), bzip2 (method 12), LZMA (method 14), Zstandard (method 93), XZ (method 95) or PPMd (method 98) members and a ZIP signature at byte zero. For split ZIP sets, pass the ordered volume paths or streams to the volume overloads of `ArchiveReader.Open` or `ArchiveReader.Extract`. Set `MaxPrefixBytes` to read qualified single-disk ZIPs with prepended bytes. The input snapshot includes the opaque prefix bytes. The archive reader never interprets or executes them. See the [supported layouts](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#split-zip-and-passive-prefixes). The central directory is scanned with bounded reads before any member is opened: the member count, multi-disk layout, encryption and compression method are checked first. Layouts that different ZIP readers could resolve to different directories fail: an end-of-central-directory signature inside the comment, ZIP64 values that disagree with unmasked classic fields, file headers beyond the declared directory size, and a classic 65,535-entry archive containing an earlier ZIP64 locator that .NET Framework could follow. ZIP64 member sizes, local-header offsets and disk numbers are resolved before extraction. Every local header must match the central name, flags and compression method, including excluded files. Selected payloads are read through bounded compressed windows so the declared-length check observes the actual decoded end of the stream. Deflate data must contain a final block and end exactly at that block; truncated streams and trailing compressed bytes fail. Every member name, including directory records, passes the same path, device-name, portable-segment and collision checks as CAB and MSI members; unfiltered extraction publishes explicit empty directories. Duplicate or case-colliding names fail instead of overwriting. Selected declared lengths are charged against the expansion limits before writing; no member writes more than its declared length, a shorter member fails, and every published file matches its CRC-32, except WinZip AE-2 members, which store no CRC and are verified by their authentication code instead. Names containing non-ASCII characters carry the UTF-8 flag or come with an Info-ZIP Unicode Path extra field (0x7075) whose CRC-32 matches the stored name. Archivers such as 7-Zip and WinRAR on Japanese, Polish or other non-English Windows write that field next to the legacy name, and it takes precedence over `ZipLegacyCodePage`. It also replaces an ASCII fallback name, such as `cafe.txt` written for `café.txt`. A name with neither is read as UTF-8 when it is valid UTF-8. Otherwise the archive is still listed, with that name shown in code page 437 and a `ZIP_NAME_ENCODING` diagnostic, and reading or extracting the member asks for `ZipLegacyCodePage`, for example `1250` for a Windows Central European producer. The UTF-8 flag always takes precedence. No host-locale guessing or global encoding-provider registration occurs; decoded extraction paths still undergo collision and portable-name checks. Patched data sets, PKWARE strong encryption and other compression methods raise `NotSupportedException`. Encrypted members are covered in [Read encrypted ZIP members](#read-encrypted-zip-members).

`ArchiveExtractionOptions` bounds input bytes, member count, per-file and aggregate expansion, CAB decompression work, MSI metadata bytes, per-table rows and string-pool entries, embedded cabinet count, and path length/depth. `MaxTableRows` and `MaxStringPoolEntries` are independent limits, each defaulting to 200,000. Compound structure has separate bounds of 65,536 directory slots and 32,768 streams. MSI extraction indexes compound storage once, checks disjoint regular and mini-sector allocation with exact chain termination for every declared stream, and accepts at most 256 embedded cabinets by default, including cabinets with empty or unselected files. `IncludeFile` receives each normalized relative file path, once per logical target for MSI aliases. Every mapped CAB member length is checked against MSI FileSize even when excluded. Alias payloads are compared even when their logical file is excluded; every source row, member, cabinet and decoded byte retains its original resource charge. Results count only unique published files and their bytes.

CAB folder decompression counts toward expansion and work bounds even when its files are filtered out. The reader retains bounded input, folder frame metadata, codec history and selected or compared entry arrays, without a complete decoded-folder array. MSI alias representatives use bounded sibling comparison files rather than retaining arrays across cabinets; those files are removed after comparison or failure. Cancellation is observed during parsing, decoding, comparisons and file writes.

Call `UseTrustedInputLimits()` on reader or extraction options for input you trust, such as your own backups or build output. It lifts the size, count and work limits, and keeps path depth and length limits, `MaxCompressionRatio`, the operation budget, checksums, path safety and link handling. Untrusted input should keep the defaults.

`OpenRead` returns stored members of ar, ISO 9660, UDF, checksum-free cpio and uncompressed TAR archives (other than sparse TAR members) as seekable views of the archive rather than copies, so they are not limited by memory or `MaxTemporaryBytes`.

`MaxDecompressionWorkBytes` defaults to 2 GiB and is separate from `MaxExpandedBytes`. Before processing each CAB data frame, the extractor charges the greatest of 32 KiB, the complete frame record size, and the expanded bytes plus any MSZIP history replay. One budget covers every folder and embedded MSI cabinet, including repeated data offsets, gaps and unselected files. A cabinet with no data frames consumes no decompression work. For example, four one-byte MSZIP frames consume 128 KiB of work despite expanding to four bytes. The default permits at most 65,536 frames; larger frames or dictionary replay can exhaust it sooner. These units bound processing and frame setup rather than measuring exact CPU time.

See [SUPPORT.md](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md) for supported compression and MSI profiles. There are no native archive executables to install or download.

Pass a readable stream to `ArchiveReader.Extract` to extract content from its current position through EOF. The stream stays open. Set `SourceName` on the options to name a standalone compressed file when the wrapper carries no name.

Unfiltered ZIP and TAR extraction preserves explicit directories, including empty ones, and restores representable file and directory modification times. When a file selector is set, extraction creates the directories needed by selected files. On Linux and macOS, set `UnixPermissions` to `Execute` to restore archived execute bits, or to `All` to restore the read, write and execute bits for owner, group and others; setuid, setgid and sticky bits are never applied. Selected symbolic or hard links are refused by default; leave them out with `IncludeFile`, or set `Links` to `Skip` to leave them out, or to `Create` to create them after the files are in place: symbolic link targets must be relative and resolve inside the destination without passing through another link, and hard links must name an extracted file. `ArchiveExtractionResult.Links` lists the links created.

## Read and write ISO 9660 images

Use `ArchiveReader.Open("disc.iso")` to list files with Joliet and Rock Ridge
names. Use the ordinal-based read methods to copy files directly, or
`ArchiveReader.Extract("disc.iso", "disc")` to extract a regular-file image.
Rock Ridge links and devices appear in the inventory as metadata. Images with a
UDF file system, including UDF-only images, are read through UDF, and El Torito
boot images appear under a `[BOOT]` folder. See
[ISO 9660 support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#iso-9660-images) for the supported UDF profiles.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;
using System;

IReadOnlyList<ArchiveWriteEntry> entries = ArchiveWriteEntry.FromDirectory("disc");
using (ArchiveWriter writer = ArchiveWriter.Create("disc.iso", ArchiveFormat.Iso9660,
    new Iso9660ArchiveWriterOptions { Timestamp = DateTimeOffset.FromUnixTimeSeconds(0), FileConflict = OfficeFileConflictPolicy.Fail })) {
    foreach (ArchiveWriteEntry entry in entries)
        writer.Add(entry);
    writer.Complete();
}
```

Joliet and Rock Ridge are enabled by default. The primary view uses Level 1
8.3 aliases unless you set `Level` to `Iso9660InterchangeLevel.Level2`. The
writer accepts regular files smaller than 4 GiB and directories. See
[ISO 9660 support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#iso-9660-images) for naming limits and profiles.

## Read Windows imaging files

`ArchiveReader.Open("install.wim")` lists the files of every image in a WIM. A file
with one image shows its paths as they are; with several, each image is a folder
named by its number: `1/Windows/...`, `2/Windows/...`. Uncompressed, XPRESS and LZX
files are supported, and each file is checked against its SHA-1 as it is read. Open a
split set by passing all of its `.swm` parts in order. LZMS compression, which `.esd`
files use, is not supported. See
[WIM support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#windows-imaging-files).

## Create archives

`ArchiveWriter.Create` starts a writer for ZIP, TAR (plain or compressed), 7z, CAB, ar, cpio or ISO 9660. Add entries in order with `Add` or `AddAsync`, then call `Complete` or `CompleteAsync`, which return an `OfficeConversionReport` with the entry count and the published files. A path writer stages the archive beside the target and moves it into place only when it is finished, so the path never holds a partial archive; an existing file is replaced unless `FileConflict = OfficeFileConflictPolicy.Fail`. Disposing a writer without `Complete` also finishes the archive, with the entries added so far, even when an exception from your own code ends the `using` block. Prepare the entries before you create the writer, so that a missing source file can't replace a good archive with an empty one. After an `Add` or `Complete` that failed or was cancelled, or in which your progress callback or content stream threw, disposal leaves no file and keeps an existing one. The one exception is an entry that asks for its own compression in a format other than ZIP: it is refused, but the writer stays usable, and disposal finishes the archive with the entries before it. A progress callback that throws once the finished archive is in place doesn't undo it. A stream writer writes from the stream's current position and keeps the stream open unless the options set `LeaveOpen = false`.

`ArchiveWriter.CreateFromDirectory("site", "site.zip")` archives a whole folder in one call and takes the format from the file name unless you pass one. The archive can be inside the folder; it is left out of itself.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;
using System.Text;

// Without this setting, an existing archive is replaced.
var keepExisting = new ArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail };

// A folder, with the format taken from the file name.
ArchiveWriter.CreateFromDirectory("site", "site.tar.gz", options: keepExisting);

// The same with file times, which are left out by default so equal content gives equal bytes.
IReadOnlyList<ArchiveWriteEntry> siteEntries = ArchiveWriteEntry.FromDirectory("site", preserveFileTimes: true);
using (ArchiveWriter writer = ArchiveWriter.Create("site.zip", ArchiveFormat.Zip, keepExisting)) {
    foreach (ArchiveWriteEntry entry in siteEntries)
        writer.Add(entry);
    writer.Complete();
}

// Explicit entries, in the order given, with one member stored instead of deflated.
using (ArchiveWriter writer = ArchiveWriter.Create("report.zip", ArchiveFormat.Zip,
    new ZipArchiveWriterOptions { Timestamp = ArchiveTimestamp.FromSourceDateEpoch(), FileConflict = OfficeFileConflictPolicy.Fail })) {
    writer.Add(ArchiveWriteEntry.File("mimetype", Encoding.ASCII.GetBytes("application/example"),
        compression: ArchiveCompression.Stored));
    writer.Add(ArchiveWriteEntry.Directory("data"));
    writer.Add(ArchiveWriteEntry.File("data/summary.csv", () => File.OpenRead("summary.csv")));
    writer.Complete();
}
```

`ArchiveWriteEntry.File` takes the content as a byte array or as a callback that opens a stream when the writer reaches the entry. `ArchiveWriteEntry.FromDirectory(sourceDirectory, preserveFileTimes, preserveUnixPermissions, archiveDirectory, storeSymbolicLinks)` lists a folder's files and subfolders in ordinal path order; `archiveDirectory` places the contents under a folder inside the archive. It refuses symbolic links and reparse points unless `storeSymbolicLinks` is set (.NET 10), which stores each symbolic link as a link without following it. `unixMode` on `File` and `Directory` sets the permission bits (0 to `0xFFF`); files default to `rw-r--r--` and folders to `rwxr-xr-x`. `ArchiveWriteEntry.SymbolicLink(path, target)` and `HardLink(path, target)` add links. TAR stores both, with a pax record for long or non-ASCII targets; ZIP, 7z, cpio and ISO 9660 with Rock Ridge store symbolic links; CAB and ar refuse links. Per-entry compression applies to ZIP only. `ArchiveFormat.FromFileName("site.tar.gz")` returns the format a file name conventionally names, or null (ZIP-based packages such as `.jar`, `.nupkg`, `.whl` and `.docx` are ZIP), and `ArchiveFormat.Parse("TarGZip")` returns a format by name. Set `Progress` on the writer options to receive the running entry count and byte total. Set `VolumeSize` (64 KiB or more) on a path writer to split the archive: a ZIP becomes a split ZIP, `name.z01`, `name.z02` and so on with the destination as the last volume, which ZIP tools open as one archive; every other format is cut into numbered slices, `name.001`, `name.002` and so on, which `ArchiveReader` and 7-Zip join. `PublishedPaths` lists the files written.

ZIP defaults to Deflate (`ZipArchiveWriterOptions.Compression`), with Stored, bzip2, Zstandard and XZ available through `ArchiveCompression`. Select `ArchiveCompression.BZip2`, `ArchiveCompression.Zstandard` or `ArchiveCompression.Xz` as a writer default or for an individual file. Method 12 writes one bzip2 stream with the selected block size. Method 93 writes one checksummed, dictionary-free Zstandard frame. Method 95 writes one CRC-32 checked XZ stream with a level-selected LZMA2 dictionary and stores all empty members. All three write a ZIP CRC-32 and support staged output and signed data descriptors. Inputs known to be empty when added are stored. An unknown-length bzip2 or Zstandard member that turns out empty writes a complete empty stream. Names are written as UTF-8 and set general purpose bit 11 when they contain non-ASCII characters. ZIP64 fields are added to members whose sizes reach 4 GiB and to central-directory records whose offsets do. Direct streaming can declare ZIP64 early for a known length close to 4 GiB. For bzip2, the writer also reserves ZIP64 if its conservative packed-size bound reaches the ZIP32 limit. The end records use ZIP64 when there are 65,535 or more members or the directory crosses 4 GiB.

Set `CompressionLevel` to choose the Deflate encoder effort for ZIP, gzip, TAR with gzip wrapping, or CAB MSZIP. `Fastest` and `Fast` shorten the search for matches. `Best` and `Smallest` search further and consider additional block boundaries. `Default` balances search and size. For the same ordered input, metadata, and options, the managed encoder produces the same compressed bytes on every target framework and OS. Timestamps default to 1980-01-01 (the DOS epoch); set `Timestamp` to fix another time, which is stored as its own clock shows it and in UTC, so the bytes do not depend on the computer's time zone, or add `ClampToTimestamp` to cap only newer times as the reproducible-builds `SOURCE_DATE_EPOCH` convention describes. `ArchiveTimestamp.FromSourceDateEpoch()` reads that variable. Attributes are constant (Unix 0644 for files, 0755 for directories) and the only extra field for metadata is the UTC time of a member that has a time. `FromDirectory` orders entries by ordinal path, ignores file times unless `preserveFileTimes` is true (then a ZIP stores the local time that other programs show, with the UTC time beside it), and rejects symbolic links and reparse points.

Each member is compressed into a staging buffer first (memory up to 8 MiB, then a private temporary file) so its local header carries the exact sizes and CRC-32, and the destination does not need to be seekable. `DataDescriptors` writes members straight to the destination with data descriptors instead; members of unknown length are then limited to 4 GiB. Member names pass the same checks as extraction: no absolute paths, traversal, empty or nonportable segments, reserved device names, or case and Unicode-normalization collisions. If a source stream fails mid-member, the writer stops without a central directory, so readers reject the incomplete archive instead of accepting a truncated member.

The [ZIP writer replay](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/Archives/ZipFramedWriting/README.md) verifies bzip2 and Zstandard output with independent readers.

### Update an existing archive

```csharp
using System.Linq;
using OfficeIMO.Archives;

ArchiveEditor.Update("bundle.zip", edits => {
    int oldIndex = edits.Names.ToList().IndexOf("old-name.txt");
    edits.Rename(oldIndex, "notes.txt");
    edits.Add(ArchiveWriteEntry.File("manifest.txt", File.ReadAllBytes("manifest.txt")));
});
```

`ArchiveEditor.Update` edits ZIP, TAR (plain or compressed) and 7z files in place. The result is built beside the archive and replaces it only if the original is unchanged by then; cancellation before that leaves the original in place. Additions and replacements are written with the optional `ArchiveWriterOptions` (or the format's own options class), and the optional `ArchiveReaderOptions` bounds reading the original. TAR and 7z archives are rewritten in the same format with member content, names, modification times and the full permission mode; TAR also keeps symbolic and hard links and each member's extended attributes and other pax records. Owners and global pax records are not kept, and archives holding other link or special kinds, or encrypted 7z content, are refused.

For ZIP, the callback sees the source central-directory order. Use `Remove` or `Replace` with an original ordinal. Renaming or removing a directory record leaves its descendants' names unchanged. Retained entries use supported ZIP flags and any compression method the reader supports, with or without ZipCrypto or WinZip AES. They keep their compressed payloads, descriptors and entry metadata. Editing adjusts names and ZIP64 coordinates and preserves the declared archive comment. Padding after the end record and comment (zeros, spaces or line ends) is dropped; an update refuses a ZIP with other data there. A central-directory signed ZIP requires a separate signing workflow.

Set `ZipArchiveWriterOptions.Password` to encrypt files with AES-256 (AE-2), whatever their compression, in a new archive or when added or replaced during an update. Deflate opens in the most programs; many cannot read bzip2, Zstandard or XZ inside a ZIP. Directory records, file names and sizes remain clear. Fresh random bytes per file make encrypted output vary between runs. Set `Password` on the reader or extraction options for decryption. An update leaves retained files as they are, so a file keeps the encryption and password it already has, and files added without `Password` are not encrypted.

### Password-protected ZIPs for programs without AES support

Windows Explorer lists the files of an AES-256 ZIP but cannot extract them (checked on Windows 11 26H2), and neither can some older programs. `tar.exe` in Windows, 7-Zip and WinZip can. For a recipient whose program cannot open AES ZIPs, choose traditional ZIP encryption (ZipCrypto):

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

ArchiveWriter.CreateFromDirectory("reports", "reports.zip", options: new ZipArchiveWriterOptions {
    Password = "correct horse",
    Encryption = ZipEncryptionMethod.WeakZipCrypto,
    FileConflict = OfficeFileConflictPolicy.Fail
});
```

ZipCrypto is weak. Someone who knows about a dozen bytes of one file's data, such as the fixed start of a common file format, can decrypt the archive without the password, however long the password is. Use it only for compatibility, and keep the default for anything confidential. The password must be ASCII and not empty: programs encode other characters differently, so the writer refuses them with an `ArgumentException`.

## Read and extract cabinet sets

Pass the complete set in cabinet order, starting with cabinet index zero.
`ArchiveReader.Open` with a list of volumes inventories each logical member once. Use `PlanRead`,
`Verify`, `ReadMembers` or `CopyTo` on the returned reader. A continued
folder keeps its decoder history across cabinet boundaries and verifies the
available checksums on every physical piece.

```csharp
using OfficeIMO.Archives;

using var first = File.OpenRead("part1.cab");
using var second = File.OpenRead("part2.cab");
using var reader = ArchiveReader.Open(new Stream[] { first, second });
var verification = reader.Verify();
```

Use the volume overload of `ArchiveReader.Extract` with fresh streams to publish
selected files into a directory. Both overloads read seekable
streams from their beginning, restore their positions and leave them open.
Nonseekable streams are consumed from their current positions. Embedded link names are
inert. Supply every cabinet explicitly. The qualified set profile covers
Store, MSZIP, and LZX with a 32 KiB window. See the [CAB support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md)
for the profile and limits.

## Write MSZIP and LZX cabinets

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

byte[] report = File.ReadAllBytes("report.txt");
using (ArchiveWriter writer = ArchiveWriter.Create("report.cab", ArchiveFormat.Cab,
    new CabArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail })) {
    writer.Add(ArchiveWriteEntry.File("docs/report.txt", report));
    writer.Add(ArchiveWriteEntry.File("empty.txt", Array.Empty<byte>()));
    writer.Complete();
}
```

The CAB writer creates one self-contained CAB with one folder. MSZIP is the default. Pass `new CabArchiveWriterOptions { Compression = ArchiveCompression.Lzx }` as the third argument to `ArchiveWriter.Create` for LZX. The encoder uses a 32 KiB window, searches within each frame and stores blocks uncompressed when that takes fewer bytes. Set `OFFICEIMO_CABEXTRACT_TOOL` to the path of `cabextract` to run the independent extraction test in `OfficeIMO.Archives.Tests`.

In PSWriteOffice, run `Compress-OfficeArchive -Path ./reports -DestinationPath ./reports.cab -CabCompression Lzx` and `Expand-OfficeArchive -LiteralPath ./reports.cab -Destination ./restored`.

Files may share 32 KiB compression frames, and each frame carries its CAB checksum. Portable member names can use Unicode and contain up to 255 UTF-8 bytes. Nested paths and empty files are preserved. Directory input records files in ordinal path order and omits empty directories. CAB stores local times without a zone, with two-second precision, and 1980-01-01 by default. A given time is stored as its own clock shows it.

The writer stages compressed data in memory and spills to a private temporary file above 8 MiB. File destinations are published atomically. An existing file is replaced; set `FileConflict = OfficeFileConflictPolicy.Fail` in the writer options to refuse it. Stream destinations may be nonseekable and remain caller-owned. Cancellation before final publication leaves the stream untouched. Once publication begins, a destination I/O failure can leave a partial write on that stream.

## Read and extract 7z archives

`ArchiveReader.Open` lists a 7z archive in file-table order with validated paths and
folder ordinals. `ReadFiles` and `ReadMembers` on the reader return complete verified files.
`ArchiveReader.Extract` publishes the verified files to a fresh directory.
The managed reader supports Copy, LZMA, LZMA2, PPMd, BZip2, Deflate, Deflate64, and
branch filters including BCJ2 in solid folders.
See [7z limits and codec coverage](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#7z-reading).

## Write and read TAR and gzip

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

IReadOnlyList<ArchiveWriteEntry> entries = ArchiveWriteEntry.FromDirectory("site");
using (ArchiveWriter writer = ArchiveWriter.Create("site.tar.gz", ArchiveFormat.TarGZip,
    new ArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail })) {
    foreach (ArchiveWriteEntry entry in entries)
        writer.Add(entry);
    writer.Complete();
}

using (ArchiveReader tar = ArchiveReader.Open("site.tar.gz")) {
    foreach (ArchiveEntry entry in tar.Entries)
        Console.WriteLine($"{entry.Kind} {entry.Path} {entry.Length} {entry.LinkTarget}");
    IReadOnlyList<ArchiveEntryData> files = tar.ReadFiles();
}
ArchiveReader.Extract("site.tar.gz", "site-copy");

using (var source = File.OpenRead("data.csv"))
    OfficeFile.Write("data.csv.gz", target => ArchiveCodec.Compress(source, target, ArchiveCompression.GZip,
        new ArchiveCompressionOptions { FileName = "data.csv" }), OfficeFileConflictPolicy.Fail);
```

The TAR writer writes POSIX ustar headers and adds a pax extended header only when a name is longer than ustar can split, contains non-ASCII characters, a size reaches 8 GiB or a time falls outside the ustar range. Owner and group are 0 with empty names, files are 0644 and directories 0755, times follow the same `Timestamp` rules as ZIP with the Unix epoch as default, and the archive ends with two zero blocks padded to a 10,240-byte record. TAR compression comes from the format: `ArchiveFormat.TarGZip` wraps the archive in one gzip member with no file name and a zero MTIME. The output is identical on every platform and target framework.

`ArchiveReader.Open` and `ArchiveReader.Extract` accept plain TAR and TAR compressed with gzip, Zstandard, xz, lzip, LZ4, bzip2 or Unix compress (.tar.gz, .tar.zst, .tar.xz, .tar.lz, .tar.lz4, .tar.bz2, .tar.Z), detected from content. `ArchiveReader.Extract` also writes out a single Zstandard, xz or lzip file under the package name without its suffix (`.zst`, `.xz` or `.lz`), or as `content` when the package name has no such suffix, since those formats store no name. Decoded content is a TAR when its first header is checksum-valid, or when it is made only of zero blocks; a file that merely starts with zero blocks stays a file; the windows those streams declare are bounded by `MaxWindowBytes` (default 64 MiB). They read ustar, pax (`x` and `g` headers with `path`, `linkpath`, `size` and `mtime`), GNU (`L` and `K` long names, base-256 numbers) and v7 headers, check every header checksum, and require each member's content to lie inside the input. An empty pax value deletes the field: a deleted `mtime` is reported as unknown and a deleted `path` is rejected. Leading `./` segments are removed. Symbolic links, hard links and device or FIFO records are listed with their authored targets. Extraction fails if one is selected, so exclude them with `IncludeFile`. For links you can instead set `Links` to `Skip` or `Create`; device and FIFO records are never created. `ReadFiles` returns only regular files. GNU sparse members are supported, in the old GNU and the PAX 0.0, 0.1 and 1.0 formats. Multi-volume members are rejected. Names and link targets that are not valid UTF-8 are rejected unless `TarLegacyCodePage` names their code page, for example `28591` for Latin-1; other pax values, such as binary extended attributes, can hold any bytes. The entry count, per-member and aggregate expansion, path depth and path length limits apply as they do to ZIP. A compressed TAR is decompressed into private staging bounded by `MaxExpandedBytes` plus 8 KiB per permitted entry and 1 MiB. The staging stays in memory up to 16 times the compressed size, but at least 8 MiB and at most 64 MiB, and otherwise uses a private temporary file.

The gzip writer writes RFC 1952 members with the same managed Deflate encoder, and the reader reads concatenated members, verifying each member's CRC-32 and length, an optional header CRC, and that nothing but zero padding follows the last member. `ArchiveReader.Extract` writes a single-file gzip under its stored name, or the package name without `.gz`; the name passes the usual path checks.

## Read archives forward

```csharp
using OfficeIMO.Archives;

using var client = new HttpClient();
using Stream input = await client.GetStreamAsync("https://example.com/logs.tar");
foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(input)) {
    if (item.Entry.Kind != ArchiveEntryKind.File) continue;
    using Stream content = item.OpenRead();
    // Read the content before the enumeration moves to the next member.
}
```

`ArchiveReader.Enumerate` lists members in stored order while reading the stream forward from its current position. A plain TAR stream is read as it arrives: only the current header is held, so archives of any size stream in bounded memory, and each member's content is readable until the enumeration moves on. Every other format, compressed TAR included, is first staged in private storage (memory up to 64 MiB, then a temporary file) within `MaxInputBytes`. Sparse TAR members are refused on the streaming path. The stream stays open.

### Read a ZIP as it arrives

The directory that decides which members a ZIP has is at its end, so `Enumerate` stores a ZIP before it lists it. Set `ReadZipForward` to read the members from the headers in front of them instead, for example from an upload:

```csharp
using OfficeIMO.Archives;

using Stream upload = File.OpenRead("upload.zip"); // or the body of a web request
var options = new ArchiveReaderOptions { ReadZipForward = true };
var received = new List<(string Name, string TemporaryFile)>();
try {
    foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(upload, options)) {
        if (item.Entry.Kind != ArchiveEntryKind.File) continue;
        using Stream content = item.OpenRead();
        string temporaryFile = Path.GetTempFileName();
        received.Add((item.Entry.Path, temporaryFile));
        using Stream target = File.Create(temporaryFile);
        content.CopyTo(target);
    }
    // The enumeration ended without an exception, so the directory agrees with what was read.
    foreach (var (name, temporaryFile) in received)
        Console.WriteLine($"{name}: {new FileInfo(temporaryFile).Length} bytes"); // use the files here
} finally {
    foreach (var (_, temporaryFile) in received) File.Delete(temporaryFile);
}
```

- Keep what you read apart until the enumeration has ended. The headers and the directory can disagree, and other programs follow the directory. At the end the reader checks the directory with the rules `Open` uses and compares the name, position, sizes, checksum, method and encryption of every member. It throws `OfficeInvalidFileException` when a member is missing, added, repeated or different. `ArchiveStreamEntry.IsProvisional` is true until that check has passed. If you stop early, it was never made.
- `OpenRead` returns a file only after its length, checksum and, for AES, authentication code were checked, as it does for a stored ZIP. The reader holds one member at a time, compressed and decoded, each in memory up to 8 MiB and then in a temporary file. As with `Open`, a decoded member larger than `MaxTemporaryBytes` stays in memory instead, up to `MaxEntryBytes` and at most 2 GiB, so lower `MaxEntryBytes` too when you need to bound memory. The size, count, work and input limits, passwords and cancellation apply as usual.
- Members have to follow each other without gaps, and the directory has to follow the last one. A size that comes after the content is accepted for unencrypted Deflate, which marks its own end. Stored, encrypted and other content without a size in its header is refused with `NotSupportedException`, because nothing marks where it ends.
- Links and Unix permissions are recorded only in the directory. `UnixMode` is null, and an archive with symbolic links is refused at the end. `LastWriteTime` comes from the member's header.
- Paths are reported as stored, as with `Open`. Check `ArchiveEntry.Path` before you use it as a file name, or use `Extract`, which does.

A ZIP that doesn't start with a member, such as a self-extracting program, is stored first as without the setting.

## Compress and decompress single streams

`ArchiveCodec` handles one compressed stream at a time. `Compress` and `CompressAsync` write gzip, bzip2, xz, lzip, LZ4, Zstandard and Brotli, and `CreateCompressionStream` returns a stream that compresses what is written to it and finishes the stream when disposed. `Decompress` and `DecompressAsync` also read LZMA-alone and Unix compress, detect the method from the content, verify every checksum the format carries, and return an `ArchiveDecompressionResult` with the `Method`, decoded `Length`, `MemberCount` and, for gzip, the stored `FileName` and `ModificationTime`. Brotli and LZMA-alone have no signature: set `ArchiveDecompressionOptions.Method` for them. `Decompress` writes output as it is decoded, so a failure can leave partial output; `DecompressAsync` writes to the destination only after the whole stream is decoded and verified.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (var source = File.OpenRead("logs.xz")) {
    // The file appears only when everything was read, and an existing one is never replaced.
    OfficeFile.Write("logs", target => {
        ArchiveDecompressionResult result = ArchiveCodec.Decompress(source, target);
        Console.WriteLine($"{result.Method}: {result.Length} bytes");
    }, OfficeFileConflictPolicy.Fail);
}
```

## Read LZMA-alone and ZIP LZMA

`ArchiveReader.Open("file.txt.lzma")` inventories one file named `file.txt`. A path's file name or the `SourceName` option selects LZMA-alone by its final `.lzma` suffix, in any case. The stream header has no magic signature. A name such as `site.tar.lzma` yields one file named `site.tar`.

Call `ArchiveCodec.Decompress(source, destination, new ArchiveDecompressionOptions { Method = ArchiveCompression.Lzma })` to select the format explicitly for an unnamed stream. The complete input runs from the source's current position through EOF. The decoder verifies the framing and applies input, dictionary, output, and work limits before publishing decoded bytes. Both streams remain open. LZMA-alone carries no checksum, so verification reports structural integrity.

ZIP method 14 is available through the normal read, verification and extraction APIs. The member's marker flag must match its actual finish, the compressed extent must be consumed completely, and the decoded length and CRC must match. See the [supported layouts and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md).

## Read and write bzip2

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using var source = File.OpenRead("reports.tar");
OfficeFile.Write("reports.tar.bz2", target => ArchiveCodec.Compress(source, target, ArchiveCompression.BZip2), OfficeFileConflictPolicy.Fail);
```

`ArchiveCodec.Decompress` accepts concatenated bzip2 members and verifies their
block and combined checksums. `ArchiveFormat.TarBZip2` writes a .tar.bz2 directly
through `ArchiveWriter`. The archive engine also reads ZIP method 12
members and 7z BZip2 folders, including solid folders. ZIP and 7z verify the
complete packed window and the container's own member checksums. For decoding
limits and the supported profiles, see [Archive support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md).

## Read and write Brotli

Use `ArchiveCodec.Decompress` with `Method = ArchiveCompression.Brotli` for one complete RFC 7932 stream,
including streams with the built-in dictionary or metadata blocks. The result's `Length` is the decoded byte count. It checks
block lengths, padding and exact EOF. Brotli provides no content checksum. Archive verification
reports structural checks for Brotli-wrapped content. `ArchiveDecompressionOptions` bounds input,
output, declared history and decompression work. The RFC's windows range from 1 KiB minus
16 bytes to 16 MiB minus 16 bytes. The large-window extension is unsupported.

Use `ArchiveCodec.Compress` or `CreateCompressionStream` with `ArchiveCompression.Brotli` for deterministic
output. Disposing the compression stream finishes it. `Fastest`, `Fast`, `Default`, `Best` and `Smallest` declare 18, 19, 20,
20 and 21 window bits respectively. `ArchiveFormat.TarBrotli`
writes a `.tar.br` with that encoder.

`ArchiveReader.Open`, `ArchiveReader.Extract` and the Reader adapter select Brotli from a
`.br` or `.tar.br` source name. Set `SourceName` on the options when opening a stream. Brotli has no
magic signature, so signature-only detection cannot identify it.

### Compress on several threads

xz and Zstandard can split the input into parts of a fixed size and encode the parts at once on several threads. Set `PartSize` (64 KiB to 1 GiB) and `MaxDegreeOfParallelism` on `ArchiveCompressionOptions`, or on `ArchiveWriterOptions` for .tar.xz, .tar.zst and ZIP members compressed with xz or Zstandard. Part boundaries depend only on `PartSize`, so the output is the same for every thread count and every pattern of writes, and a build on a one-core machine gives the same bytes as one on a 32-core machine.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

var options = new ArchiveCompressionOptions { PartSize = 16 * 1024 * 1024, MaxDegreeOfParallelism = Environment.ProcessorCount };
using (var source = File.OpenRead("dump.sql"))
    OfficeFile.Write("dump.sql.xz", target => ArchiveCodec.Compress(source, target, ArchiveCompression.Xz, options), OfficeFileConflictPolicy.Fail);
```

Each xz part is one Block whose header records its compressed and uncompressed sizes and whose dictionary is the level's or, for a smaller part, the smallest power of two that holds the part, so `xz -T` can also decode the parts in parallel. A Zstandard part is a run of blocks in the same frame that refers to nothing in an earlier part, and its window is no larger than the part. Matches don't cross part boundaries, so small parts cost some ratio; parts of a few MiB or more stay close to one-part output. Up to `MaxDegreeOfParallelism` parts are encoded at once while one more is filled, and each keeps its input buffer, encoded output and encoder until the writer is disposed, so memory grows with the thread count. Without `PartSize` the input is encoded as one part on the calling thread, as before.

### Seekable Zstandard

Set `ZstandardSeekTable` together with `PartSize` to write each part as its own frame and end the stream with a seek table, as the [Zstandard seekable format](https://github.com/facebook/zstd/blob/dev/contrib/seekable_format/zstd_seekable_compression_format.md) describes. The table sits in a skippable frame, so decoders that don't use it and read every frame still decode the whole stream (one that stops after the first frame returns only the first part), while readers that do skip the frames before a range and decode only the frames it touches.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

var options = new ArchiveCompressionOptions { PartSize = 1024 * 1024, ZstandardSeekTable = true };
using (var source = File.OpenRead("app.log"))
    OfficeFile.Write("app.log.zst", target => ArchiveCodec.Compress(source, target, ArchiveCompression.Zstandard, options), OfficeFileConflictPolicy.Fail);

using ArchiveReader reader = ArchiveReader.Open("app.log.zst");
using Stream content = reader.OpenRead(0);
content.Position = 200L * 1024 * 1024;    // seeks without decoding
var buffer = new byte[4096];
int read = content.Read(buffer, 0, buffer.Length);    // decodes only the frame that holds this position
```

`ArchiveReader.OpenRead` returns a seekable stream for a single Zstandard file with a seek table, from OfficeIMO or another producer. It decodes a whole frame when a read first reaches it and checks the frame against its table entry and checksums, so damage in a frame that is never read isn't reported. The exception is the start of the file: `ArchiveReader.Open` decodes frames until it has the first 512 bytes, to tell a TAR from a single file, so damage in a nonempty frame among them fails the open. Every frame decode, including one repeated after a seek, counts its decoded bytes against the operation's `MaxExpandedBytes` and `MaxCompressionRatio`. A frame that doesn't match its entry or checksum fails the read with `OfficeInvalidFileException`, and a frame whose window exceeds `MaxWindowBytes` fails it with a limit error. A compressed TAR with a seek table and a table that can't be used (inconsistent sizes, or an entry larger than `MaxWindowBytes`) are read the usual way, decoding the whole stream first.

## Decompress Zstandard

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (var source = File.OpenRead("events.json.zst"))
    OfficeFile.Write("events.json", target => ArchiveCodec.Decompress(source, target), OfficeFileConflictPolicy.Fail);

ZstandardDictionary dictionary = ZstandardDictionary.Load(File.ReadAllBytes("messages.dict"));
using (var source = File.OpenRead("message.zst"))
    OfficeFile.Write("message.txt", target => ArchiveCodec.Decompress(source, target,
        new ArchiveDecompressionOptions { ZstandardDictionary = dictionary }), OfficeFileConflictPolicy.Fail);
```

The Zstandard writer writes one checksummed frame, against a dictionary when `ArchiveCompressionOptions.ZstandardDictionary` sets one (see [Zstandard dictionaries](#zstandard-dictionaries)). The five compression levels select windows of 64 KiB, 256 KiB, 2 MiB, 4 MiB and 8 MiB from Fastest through Smallest. The encoder can match across blocks, reuse recent distances, and build Huffman and FSE tables from the observed symbols. ZIP members and compressed TAR streams use the same encoder.

## Zstandard dictionaries

Small inputs such as JSON records, log lines or messages have little inside them to match, so they barely compress on their own. A dictionary trained on samples of them holds the content they share, with entropy tables for their symbols, and every frame starts from it.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

ZstandardDictionary dictionary = ZstandardDictionary.Train(
    Directory.EnumerateFiles("samples").Select(File.ReadAllBytes), maxSize: 64 * 1024);
OfficeFile.Write("records.dict", target => target.Write(dictionary.ToBytes()), OfficeFileConflictPolicy.Fail);

var options = new ArchiveCompressionOptions { ZstandardDictionary = dictionary };
using (var source = File.OpenRead("record.json"))
    OfficeFile.Write("record.json.zst", target => ArchiveCodec.Compress(source, target, ArchiveCompression.Zstandard, options), OfficeFileConflictPolicy.Fail);
```

`ZstandardDictionary.Train` keeps segments that at least two samples share, preferring those most samples share, and tries several segment lengths, keeping the one whose content compresses the samples smallest. It then builds the literal, literal length, match length and offset tables from compressing the samples against that content, and writes the RFC 8878 dictionary format with an ID that frames record. The same samples always give the same dictionary. `zstd -D` reads both the dictionary and frames compressed with it, and `ArchiveCompressionOptions.ZstandardDictionary` takes dictionaries from `zstd --train` too. The encoder starts each frame with the dictionary content as history and its repeat offsets and tables, which a block reuses when they code its symbols in fewer bits. A dictionary applies to Zstandard output without `PartSize`, because a part after the first couldn't reach it. On 500 held-out generated JSON records of about 260 bytes, a 16 KiB dictionary trained on 1,500 others brings them from 92 % of their size to 21 %, and zstd 1.5.7 at level 3 compresses them within 1 % of the size it reaches with its own `--train` dictionary from the same samples.

The Zstandard decoder reads RFC 8878 frames in managed code on every target framework. It reads concatenated frames as one stream, passes over skippable frames, and verifies declared content sizes and XXH64 content checksums. Dictionaries written by `zstd --train` and raw-content dictionaries are supported, and `ZstandardDictionary.LoadRaw` keeps content that starts with the dictionary magic number as raw content; a frame that names a different dictionary ID is rejected. Windows are limited by `MaxWindowBytes` (64 MiB by default, enough for zstd levels up to 19; `--ultra` levels 20 to 22 need up to 128 MiB) and each frame starts with a buffer for its dictionary and two blocks; history grows towards the window only as output is produced. Single-segment frames have no window descriptor, so their declared content size is their window and is held to the same limit, as zstd does; so is the content of a supplied dictionary. Output is bounded by `MaxExpandedBytes`. Malformed input raises `OfficeInvalidFileException` with the byte offset and the structure expected there. Output is written block by block, so a failure can leave partial output in the destination.

## Work with xz and lzip

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (var source = File.OpenRead("report.txt"))
    OfficeFile.Write("report.txt.xz", target => ArchiveCodec.Compress(source, target, ArchiveCompression.Xz), OfficeFileConflictPolicy.Fail);

using (var source = File.OpenRead("notes.lz"))
    OfficeFile.Write("notes", target => ArchiveCodec.Decompress(source, target), OfficeFileConflictPolicy.Fail);
```

The xz reader reads concatenated xz streams with stream padding. A block can use up to three Delta, x86, PowerPC, IA-64, ARM, ARM Thumb, SPARC, ARM64 or RISC-V filters before LZMA2. It verifies CRC-32, CRC-64 or SHA-256 block checks on the restored bytes and checks declared block sizes, the index and the footer. The lzip reader reads concatenated lzip members and verifies each member's CRC-32, data size and member size. It rejects data after the last member.

Both readers stream the decoded payload through a sliding dictionary and fixed working buffers. The XZ reader also keeps per-block records and buffers the index for verification. `MaxWindowBytes` defaults to 64 MiB, which fits `xz -9` and `lzip -9`. The output is limited by `MaxExpandedBytes`. `MaxDecompressionWorkBytes` covers decoded bytes, each block or member, and each xz inverse filter pass. Malformed input raises `OfficeInvalidFileException` with the byte offset. Output is written as it is decoded, so a failure can leave partial output in the destination.

`ArchiveCodec.Compress` and `CreateCompressionStream` write a deterministic xz stream with a CRC-32 Block Check. Without `PartSize`, nonempty input uses one Block and keeps the dictionary across its LZMA2 chunks. The levels use dictionaries of 64 KiB, 1 MiB, 8 MiB, 32 MiB and 64 MiB from Fastest through Smallest. The higher levels use a binary-tree match finder and bounded minimum-cost parsing. The 7z writer uses the same encoder for LZMA and LZMA2 folders. Empty input produces a valid zero-Block stream. Both APIs support nonseekable destinations. Dispose the stream from `CreateCompressionStream` to append its Index and Footer.

For lzip, they write one member with the same LZMA encoder (literal context 3, position bits 2), an end-of-stream marker and the CRC-32, data size and member size trailer. The dictionary size follows the level, as for xz. The output is the same for the same input and level on every target framework and OS, and `lzip -t` accepts it. Dispose the stream from `CreateCompressionStream` to write the end marker and trailer.

## Read ZIP content in memory

`ReadFiles` on a reader returns complete selected files after validating their lengths, framing and checksums, for every supported format. It creates no filesystem output and executes no content.

```csharp
using OfficeIMO.Archives;

using var package = ArchiveReader.Open("package.zip", new ArchiveReaderOptions {
    MaxInputBytes = 32L * 1024 * 1024,
    MaxEntryBytes = 8L * 1024 * 1024,
    MaxExpandedBytes = 64L * 1024 * 1024
});
var files = package.ReadFiles(entry => entry.Path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
foreach (ArchiveEntryData file in files)
    Console.WriteLine($"{file.Entry.Path}: {file.Bytes.Length} bytes");
```

Each `Bytes` is a `ReadOnlyMemory<byte>` that stays usable after the reader is disposed. A failure returns no partial result. Limits bound logical input and decoded content; buffers and result copies add managed-memory overhead.

## Read ordered volumes and prefixed ZIPs

Supply every volume in archive order. The volume overloads of `ArchiveReader.Open` and `ArchiveReader.Extract` take a list of paths or streams and read ZIP, 7z, CAB, legacy RAR and RAR5 sets and detect the format from the leading bytes of the set. ZIP accepts both disk-relative sets and byte-sliced sets. Any other format split into byte slices, such as `backup.tar.gz.001`, `.002`, is joined and read as one archive. A single `.001` path, in a list or on its own, also opens its consecutively numbered siblings. The last volume of a split ZIP doesn't name the others, so opening it alone fails with a message that says to pass all of them.

```csharp
using OfficeIMO.Archives;

using var split = ArchiveReader.Open(new[] {
    "backup.z01", "backup.z02", "backup.zip"
});
var verification = split.Verify();

using var prefixed = ArchiveReader.Open("backup.sfx", new ArchiveReaderOptions {
    MaxPrefixBytes = 256 * 1024
});
```

Pass the same list to `ArchiveReader.Extract` to publish a verified extraction.

For legacy RAR, pass the first `.rar` and its `.r00`, `.r01` and later paths, or `.part01.rar`, `.part02.rar` and later paths. See the [legacy RAR support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#legacy-rar-reading) for the compressed, solid and encrypted profiles. Archives RAR 6.24 writes with default settings open, including executables and other files it compresses with a filter, and so do members that use PPMd.

## Read encrypted ZIP members

Set `Password` on reader or extraction options to open members encrypted with traditional ZipCrypto or WinZip AES (AE-1 and AE-2, 128, 192 and 256-bit keys), with any compression method the reader supports. The password is encoded as UTF-8; ASCII passwords match every producer. Unencrypted members in the same archive read as before.

```csharp
using OfficeIMO.Archives;

using var package = ArchiveReader.Open("package.zip", new ArchiveReaderOptions { Password = "correct horse" });
var files = package.ReadFiles();
```

Legacy RAR members and headers encrypted with AES-128 use the same option. That format has no password check, so a wrong password and damaged data raise the same exception.

A missing password, or one that fails the member's password check, raises `OfficePasswordException`; its `Reason` (`Required` or `Incorrect`) tells the two apart and `Item` names the member. The password checks are short (two bytes for WinZip AES, one for ZipCrypto), so a wrong password occasionally passes them: for WinZip AES it then fails the authentication code and raises `OfficeInvalidFileException`, and for an empty ZipCrypto member, which has no data to fail a CRC, it goes undetected. Opening without a password still lists encrypted members, with the `ZIP_PASSWORD` diagnostic and their real compression method. WinZip AES members are authenticated before any plaintext is returned: a changed ciphertext or authentication-code byte raises `OfficeInvalidFileException` at the offset of the authentication code. A changed salt or password-verifier byte usually fails the password check first and raises `OfficePasswordException`. AE-2 members store no CRC, so the authentication code is their only integrity check; AE-1 members check both. Traditional ZipCrypto has a one-byte password check, so a wrong password can also surface as a decompression or CRC failure after decoding; that case is reported as `OfficePasswordException` too, since it cannot be told apart from a damaged member. ZipCrypto is weak encryption and only keeps out casual readers. WinZip AES uses the platform's AES, HMAC-SHA1 and PBKDF2, which browser WebAssembly does not provide.

For metadata selection with ingestion warnings, call `Traverse` with `ArchiveTraversalOptions` on any reader. Traversal skips individual entries with a warning for unsafe paths, depth, size and compression ratio, stops at the selected-count and combined-size limits, and does not read member contents. Read the accepted members with `OpenRead`, `ReadMembers` or `ReadFiles`.

Configured quota exhaustion throws `OfficeLimitExceededException` with `Owner = "archives"`, the stable limit property or parameter name in `LimitName`, and its effective value in `Limit`. This includes `maxSelectedBytes` for a batch and fixed MSI compound ceilings (`MaxDirectoryRecords` and `MaxStorageStreamCount`). A reduced native remaining allowance can report zero; an array-backed read reports the smaller of its requested byte limit and `Int32.MaxValue`. Native structured failures remain in `InnerException`. Catch this type separately when resource failures must stop a larger operation. `OfficeInvalidFileException` means malformed, inconsistent or unsafe content; when the failing structure is known, the message names the container or codec and `Offset` gives its byte position in the input (ZIP, 7z, CAB, TAR, gzip and the stream codecs report it); `OfficePasswordException` a missing or wrong password; `NotSupportedException` an unsupported source profile. All three derive from `IOException`. Quota failures preserve extraction rollback. Reader stream overloads restore the caller’s position.

Set `MaxCompressionRatio` on reader or extraction options to stop an operation whose decoded output grows beyond that multiple of the compressed input it has read. It is off by default and applies to the whole operation; `ArchiveTraversalOptions.MaxCompressionRatio` skips individual members by their declared sizes instead.

## Recover members from a damaged archive

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (var damaged = File.OpenRead("damaged.tar.gz")) {
    OfficeFile.Write("repaired.tar.gz", repaired => {
        ArchiveRecoveryResult report = ArchiveRecovery.Recover(damaged, repaired);
        foreach (ArchiveSkippedRange range in report.SkippedRanges)
            Console.WriteLine($"Skipped {range.Length} bytes at {range.Offset}: {range.Reason}");
        foreach (ArchiveSkippedMember member in report.SkippedMembers)
            Console.WriteLine($"Skipped {member.Path}: {member.Reason}");
    }, OfficeFileConflictPolicy.Fail);
}
```

Reading and extraction never guess past damage. `ArchiveRecovery.Recover` is the opt-in path that writes the members that still pass their format's checks to a new archive, which then passes the normal checks:

- **ZIP** is scanned for local headers, so it recovers without its central directory. A member is kept only when its stored or Deflate payload decodes completely and matches its CRC-32; sizes can come from the local header, a ZIP64 extra field, a Deflate data descriptor or a signed Store descriptor at a record boundary.
- **TAR**, plain or compressed with gzip, Zstandard, xz, lzip, LZ4, bzip2 or Unix compress, is scanned for checksum-valid headers on 512-byte boundaries, so members after a damaged header or body are still found. A compressed TAR is decoded as far as its stream allows; `DecodingError` says where it stopped. TAR stores no content checksum, so its members carry only `ArchiveIntegrityChecks.Structure` unless the whole compressed stream decoded and matched its own checksum. A member whose extended header was lost is recovered under the shorter name in its own header.
- **7z, RAR, CAB, MSI, ar, cpio, ISO and WIM** are read through their own directory, and every member that passes `ArchiveReader.Verify` is kept; `SkippedMembers` lists the rest with their verification codes. If the directory itself cannot be read, there is nothing to recover from and the read error is thrown.

Set `ArchiveExtractionOptions.IncludeFile` to select normalized paths. The predicate receives files and links once each. With a filter, explicit directories are omitted. `ExcludedPaths` reports these omissions separately from damage. `Progress` reports each file written. Use `ArchiveExtractionLink.Skip` to omit links. ZIP stores Unix link types in its central directory. Without a usable directory, local records only identify files and directories, so a link target can be recovered as regular file data. Recovery writes archive records, so filesystem conflict and permission settings do not apply.

ZIP is rewritten as ZIP and TAR as TAR with the same compression and Unix modes, except that a `.tar.Z` becomes a plain TAR; the other formats become ZIP. The report's `OutputFormat` names the result and `SourceFormat` the detected input; pass `format` when the start of the archive is too damaged to detect. For ZIP and TAR, every scanned byte is either part of a recovered or excluded member or in one of `SkippedRanges`, with the reason, such as a checksum mismatch, a truncated body or the original central directory. Encrypted ZIP members, unsafe and colliding paths, members beyond the extraction limits, and links or special members the new archive cannot store are skipped. Encrypted 7z and RAR members are decrypted with the reader's `Password` and written without encryption unless the repaired ZIP gets its own `ZipArchiveWriterOptions.Password`. Each recovered member's `IntegrityChecks` says what was verified: a TAR member with a valid header and a complete but corrupted body is still kept. In PowerShell, `Repair-OfficeArchive` does the same from file to file.

## Compute checksums

`Crc32`, `Crc32C`, `Crc64` (ECMA-182, as in xz), `Adler32`, `XxHash32` and `XxHash64` in `OfficeIMO.Archives.Compression` share one shape: `Append` data incrementally, `GetCurrentHash` at any point, `Reset` to start again, or the static `Hash` for one buffer. They are the implementations the archive readers and writers use, with hardware CRC instructions where the platform has them.

## Verify, copy and budget related containers

```csharp
using OfficeIMO.Archives;

var budget = new ArchiveOperationBudget(new ArchiveOperationLimits {
    MaxInputBytes = 256L * 1024 * 1024,
    MaxExpandedBytes = 512L * 1024 * 1024,
    MaxSelectedBytes = 128L * 1024 * 1024,
    MaxDepth = 3
});
using var inventory = ArchiveReader.Open("bundle.zip", new ArchiveReaderOptions {
    OperationBudget = budget
});
var verification = inventory.Verify();
foreach (var member in verification.Members)
    Console.WriteLine($"{member.Entry.Ordinal}: {member.Status} {member.Code}");

// Use budget.CreateNested() when opening a returned member as another container.
// OpenRead and ReadMembers also work for ZIP, preserving duplicate source ordinals.
```

`Verify` reports `Verified`, `Unsupported`, `Invalid`, `PasswordRequired` or `PasswordRejected` for each selected ordinal, with a diagnostic code and an offset when the decoder reports one. Verification decodes each selected CAB, MSI or 7z folder and each required RAR solid prefix once, using a discard sink. A corrupt RAR member fails verification along with selections that depend on it. Earlier verified members retain their outcome. Cancellation and quota exhaustion throw instead of returning an incomplete report.

`ReadMembers(ordinals, maxSelectedBytes, ArchiveMemberStorage.TemporaryFile)` verifies the entire selection before returning any result. It decodes each shared group once and keeps selected bytes in one private file capped by `maxSelectedBytes`. `MaxTemporaryBytes` (256 MiB by default) caps the peak combined size of that output file and the active 7z folder's BCJ2 intermediate files. The returned batch owns the file and its bounded, read-only member streams. Dispose the batch after use. The streams remain usable after the reader is disposed.

Opening an archive checks the input and entry-count limits. `MaxEntryBytes`
applies to the members you read or extract, so an archive with a larger member
can still be listed. A compressed single file is decoded when it is opened,
within `MaxExpandedBytes`. RAR5 inventory exposes `Rar5SolidGroupOrdinal`
for members that share decoder state. Use `PlanRead` to include required
predecessors and the actual source cost of a file-copy reference.

`inventory.CopyTo(ordinal, destinationStream, cancellationToken)` writes a verified member at the destination's current position and leaves that stream open. The member is verified before the destination receives bytes. The copy streams bounded chunks into private staging, in memory for members up to 8 MiB and in a temporary file above that. For CAB, MSI and 7z, it verifies the complete containing folder, including unselected siblings. From the second read of the same 7z solid folder, a folder of up to 32 MiB stays decoded until another one is read, so reading its files one at a time doesn't repeat the work. RAR5 also verifies required solid predecessors and declared split-part checksums. Corrupt content leaves the destination untouched. Cancellation or a destination I/O failure during the final copy can leave a verified prefix; the caller owns output rollback. `MaxTemporaryBytes` limits the decoded staging file for one copy and any BCJ2 intermediate files (default 256 MiB). The combined declared size is checked before staging or read charges. Input snapshots, returned in-memory content and filesystem extraction destinations have separate limits. Temporary files are removed when the operation exits, including cancellation and I/O failure. ZIP input spills above 64 MiB and remains bounded by `MaxInputBytes`; CAB/MSI input and complete in-memory member reads retain managed array limits.

Pass the same `ArchiveOperationBudget` to related operations and `CreateNested()` to child containers. It tracks cumulative compressed input, admitted entries, attempted expanded bytes, selected payload admission, processing work and maximum depth across inspection, reading, verification, copying and extraction. MSI File rows and embedded CAB records both count toward the entry limit. A split RAR5 or legacy RAR member counts once across all its volume parts. Repeated and failed attempts keep charges already reserved; disposing results does not refund them. These are logical admission limits, not measurements of live retained memory or process RSS. Existing per-container limits still apply. Without an explicit shared budget, standalone Archives calls retain their existing per-container allowances.

`ResourceUsage` on a reader, verification result or extraction result reports a detached snapshot of the shared counters. Quota exceptions use `Operation.MaxInputBytes`, `Operation.MaxEntryCount`, `Operation.MaxExpandedBytes`, `Operation.MaxSelectedBytes`, `Operation.MaxDecompressionWorkBytes` or `Operation.MaxDepth` for shared-limit identity. CAB processing charges each reached frame as described above, including unselected solid-folder work. ZIP reads reserve compressed bytes plus twice declared expansion to account for framing validation and decoding; these units are not exact CPU time. Metadata-only traversal charges input and physical entries, and traversal of an open reader does not charge its input twice.

See [the opt-in qualification consumer](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/Archives/README.md) for independent producer and package validation, including evidence boundaries.

## Write compressed TAR and 7z archives

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

var readme = ArchiveWriteEntry.File("docs/readme.txt", System.Text.Encoding.UTF8.GetBytes("Example"));
using (ArchiveWriter tar = ArchiveWriter.Create("docs.tar.zst", ArchiveFormat.TarZstandard,
    new ArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail })) {
    tar.Add(readme);
    tar.Complete();
}
await using (ArchiveWriter sevenZip = ArchiveWriter.Create("docs.7z", ArchiveFormat.SevenZip,
    new SevenZipArchiveWriterOptions { SolidBlockSize = 64L * 1024 * 1024, FileConflict = OfficeFileConflictPolicy.Fail })) {
    await sevenZip.AddAsync(readme);
    await sevenZip.CompleteAsync();
}
```

The 7z writer records directories, empty files, UTF-16 names, UTC times
and CRC-32 for nonempty members. `Lzma2` is the default compression. With it
or `Lzma`, files share solid folders of up to 16 MiB, which makes archives of
many small files much smaller. `Stored` copies the content and gives each
nonempty file its own stream. Change the bound with `SevenZipArchiveWriterOptions.SolidBlockSize`; a file is never
split, and one larger than the bound gets its own folder. `Solid = false` gives
every file its own stream. For machine code, set
`SevenZipArchiveWriterOptions.BranchFilter` to the matching instruction set,
for example `ArchiveBranchFilter.RiscV`. The filter runs before Copy, LZMA or
LZMA2 and starts at zero in each folder. A solid folder shares one filter
across all its members. `Solid = true` also groups `Stored` files.
LZMA2 stores chunks when compression would make them larger.
Use `ArchiveFormat.TarLz4` for .tar.lz4, `ArchiveFormat.TarXz` for .tar.xz,
`ArchiveFormat.TarLzip` for .tar.lz and `ArchiveFormat.TarBrotli` for .tar.br. An empty .tar.xz still contains the
TAR end records and record padding inside one xz Block.
The Zstandard and LZ4 writers emit bounded, checksummed frames.

With `Lzma` and `Lzma2` the 7z header is LZMA-encoded too, as 7-Zip does by
default, unless it is very short. Archives with many members or long shared path
prefixes get noticeably smaller; the output stays deterministic. Set
`SevenZipArchiveWriterOptions.CompressHeader` to choose it yourself.

Set `Password` to encrypt every data folder with 7z AES-256. Names stay
listable without the password unless `EncryptHeader` is also set. Each folder
uses a random IV, so encrypted archives differ on every run.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

ArchiveWriteEntry readme = ArchiveWriteEntry.FromFile("readme.txt"); // before the writer, so a missing file changes nothing
using (ArchiveWriter sevenZip = ArchiveWriter.Create("private.7z", ArchiveFormat.SevenZip,
    new SevenZipArchiveWriterOptions {
        Compression = ArchiveCompression.Lzma2,
        Password = "correct horse battery staple",
        EncryptHeader = true,
        FileConflict = OfficeFileConflictPolicy.Fail
    })) {
    sevenZip.Add(readme);
    sevenZip.Complete();
}
using var archive = ArchiveReader.Open("private.7z",
    new ArchiveReaderOptions { Password = "correct horse battery staple" });
```

## Read and extract RAR5 archives

```csharp
using OfficeIMO.Archives;

using var archive = ArchiveReader.Open("comic.cbr");
Console.WriteLine(archive.Comment);
foreach (ArchiveEntry entry in archive.Entries) {
    Console.WriteLine($"{entry.Path} {entry.LinkKind} {entry.Owner?.UserName}");
}
```

Use `ReadFiles` for verified file bytes or `ArchiveReader.Extract` to
publish a fresh directory. Compressed reads support methods 1–5 in unencrypted
RAR5 archives using algorithm version 0. For a 128 MiB dictionary, set
`MaxWindowBytes` to at least `128L << 20` on the reader or extraction options.
It defaults to 64 MiB and bounds decoding, including required solid
predecessors. `UseTrustedInputLimits()` raises it. Dictionaries above 1 GiB are
listed as unsupported.
This includes solid groups and compressed members split across volumes. Pass all
paths or streams in order to `ArchiveReader.Open` to inventory, plan, verify,
copy or read across the set, or to `ArchiveReader.Extract` to
publish a directory.

Set `Password` on reader or extraction options to open a
supported RAR5 AES-256 archive, including qualified solid groups and explicitly
ordered split volumes. With public headers, inventory can list encrypted
members before a password is supplied. With encrypted headers, the opening
operation requires a password.

See [RAR5 reading](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#rar5-reading) for supported profiles, integrity checks and limits.

## Read RPM and Debian packages

An RPM opens as the files it installs. A `.deb` keeps opening as the ar archive it is unless `OpenPackagesAsInstalledFiles` is set:

```csharp
using OfficeIMO.Archives;

using var package = ArchiveReader.Open("sample_1.2-3_amd64.deb", new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true });
foreach (ArchiveEntry file in package.Entries)
    Console.WriteLine($"{file.Path} {file.Length}");

ArchiveReader.Extract("sample-1.2-3.x86_64.rpm", "sample-files", new ArchiveExtractionOptions {
    Links = ArchiveExtractionLink.Skip
});
```

Reading, verifying and extracting check each file against the digest the package declares for it, unless the platform lacks its
algorithm; `Verify` lists `Digest` only for files it checked. `ReadLinuxPackageInfo` reads
either format without decompressing its files and needs no option:

```csharp
using OfficeIMO.Archives;

LinuxPackageInfo metadata = ArchiveReader.ReadLinuxPackageInfo("sample-1.2-3.x86_64.rpm");
Console.WriteLine($"{metadata.Name} {metadata.FullVersion} ({metadata.Architecture})");
foreach (LinuxPackageDependency dependency in metadata.Dependencies)
    Console.WriteLine($"{dependency.Kind}: {dependency}");
foreach (LinuxPackageScript script in metadata.Scripts)
    Console.WriteLine($"{script.Name}: {script.Text}");
```

Scripts are never run and OpenPGP signatures are never verified; `IsSigned` only says that an RPM carries one. See the
[supported package profile](SUPPORT.md#rpm-and-debian-packages).

## Read XAR archives and macOS installer packages

A flat macOS installer package is a XAR archive and opens as one, with members such as `PackageInfo`, `Scripts` and `Payload`.
Set `OpenPackagesAsInstalledFiles` to list the files it installs instead:

```csharp
using OfficeIMO.Archives;

using var package = ArchiveReader.Open("sample.pkg", new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true });
foreach (ArchiveEntry file in package.Entries.Where(entry => !entry.IsAssociatedFile))
    Console.WriteLine($"{file.Path} {file.Length}");

ArchiveReader.Extract("sample.pkg", "sample-files", new ArchiveExtractionOptions {
    OpenPackagesAsInstalledFiles = true,
    Links = ArchiveExtractionLink.Skip
});
```

The files of a product package are below the folder of the component they belong to, for example `tools.pkg/usr/local/bin/tool`.
Nothing is installed, scripts are never run and signatures are never verified. See the
[supported profile](SUPPORT.md#xar-archives-and-macos-installer-packages).

## Read installer metadata

`ArchiveReader.ReadMsiPackageInfo(path)` returns authored properties including the
product and upgrade codes, manufacturer, version and `ALLUSERS` value. It also
reads selected summary fields and the authored CustomAction table by default.
Both are optional. Values remain literal, and the managed reader opens only the
installer database. Use `ArchiveReader.Open` for the file and media inventory.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.Core`.
- External dependencies: `System.Memory`, `Microsoft.Bcl.AsyncInterfaces` and `System.Text.Encoding.CodePages` on `netstandard2.0` and .NET Framework 4.7.2.
- License: MIT.
