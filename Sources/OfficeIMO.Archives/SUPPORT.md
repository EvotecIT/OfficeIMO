# Archive support

## Known gaps

What to know before you rely on the package. The tables below have the details.

**Doesn't work**

- **Writing RAR, WIM, MSI, RPM, Debian packages and XAR.** They are read-only.
- **WIM files with LZMS compression and solid `.esd` files.**
- **CAB files with Quantum compression**, and writing a CAB set over several files.
- **ZIP files with PKWARE strong encryption.** ZipCrypto and WinZip AES are read and written.
- **Writing ZIP members with LZMA, PPMd or Deflate64.** They are read, and editing a ZIP keeps them.
- **Some 7z files:** encrypted BCJ2 folders, anti-items and unusual filter chains.
- **Some RAR files:** members made with versions before RAR 2.9, RAR 5 members with the newer algorithm version or an unknown size, and some encrypted RAR 5 files with service records.
- **TAR split into volumes, and thin `ar` archives.**
- **MSI files with cabinets outside the file.** The files are listed but not opened. Patches and transforms are not applied.
- **Checking who signed a package.** Signatures of RPM, Debian, XAR and macOS packages are never verified.

**Loses or changes data**

- **File dates are not stored unless you ask.** Pass `preserveFileTimes: true` to `ArchiveWriteEntry.FromDirectory` or `FromFile`. `CreateFromDirectory` gives every file the same date.
- **Editing a TAR drops file owners and global pax records.** Renaming or removing a file that a kept hard link points to fails and leaves the archive unchanged. Encrypted 7z archives, 7z archives with links and archives with device files can't be edited.
- **CAB and old RAR dates have no time zone.** They are read in this computer's zone, and so is a ZIP date without a UTC field. Dates that `makecab` wrote in the other half of the year can be an hour off, as in other tools.
- **Old file names.** ZIP and TAR names that are not UTF-8 need `ZipLegacyCodePage` or `TarLegacyCodePage`. Without it such a ZIP is listed but not extracted, and such a TAR is refused.

**Not tested, or only partly**

- ZIP files with Polish names made by Windows Explorer.
- CAB and MSI files from tools other than makecab and the 7-Zip installer have had little checking.
- .NET Framework 4.7.2 itself. The `net472` build was run on 4.8.

**Limits and speed**

- **Thousands of very small ZIP members** take longer to read one by one than with `System.IO.Compression` or SharpZipLib, because each is checked before you get it.
- **Only plain TAR, and ZIP with `ReadZipForward`, are read as they arrive.** Other formats from a stream are stored first.
- **Self-extracting files and other data before a ZIP** need `MaxPrefixBytes`.

## Operations

| Operation | Containers | Verification and ownership |
| --- | --- | --- |
| `ArchiveReader.Open` / `OpenAsync` / `PlanRead` / `OpenRead` / `ReadMembers` | ZIP, 7z, RAR5, legacy RAR, CAB, MSI, RPM, XAR, Debian and macOS installer packages (as archives, or as the files they install with `OpenPackagesAsInstalledFiles`), ar, cpio, ISO 9660, WIM, plain or compressed TAR and single compressed files | Source ordinals, verified member reads and atomic grouped selection. CAB/MSI and 7z share containing-folder reads. RAR5 and supported legacy RAR groups share required predecessor work. `OpenRead` stages a member above 8 MiB in a private temporary file when `MaxTemporaryBytes` leaves room, otherwise in memory. `OpenAsync` reads a nonseekable stream asynchronously into private staging. |
| `ArchiveReader.Traverse` | Same as `Open` | Bounded selection over the inventory with ingestion warnings; file content is not decoded or checksum-verified. |
| `ArchiveReader.ReadFiles` | Same as `Open` | Selected regular files, verified like `ReadMembers` and returned as caller-owned memory. Input streams stay open. No partial result or filesystem output. |
| `ArchiveReader.Verify` / `CopyTo` / `CopyToAsync` | Same as `Open` | Structured verification results include the integrity checks performed on each member. |
| `ArchiveReader.ReadMembers` with `ArchiveMemberStorage.TemporaryFile` | Supported regular members | Verified, read-only member streams in request order, backed by one bounded temporary file. The batch owns the file and streams. CAB/MSI, 7z and RAR5 preserve grouped decoding. |
| `ArchiveReader.Open` / `Extract` with a list of volumes | Ordered ZIP, 7z, CAB, legacy RAR and RAR5 paths or streams, and byte slices of any other format | Detects the format from the volumes, then uses that format's managed reader and its limits, inventory and extraction policies. Byte slices of other formats are joined and read as one archive, which keeps the set's name without `.001` so formats recognized by name still resolve. One inventory and ordinal space covers every volume. Caller supplies every volume in archive order; seekable inputs are restored. |
| `ArchiveReader.Enumerate` | Plain TAR read as it arrives, and ZIP with `ReadZipForward`; every other format `Open` reads, after staging the stream in private storage within `MaxInputBytes` | Members in stored order from a forward-only stream. Each member's content is readable until the enumeration moves on. Plain TAR keeps only the current header, so its memory use does not grow with the archive. Sparse TAR members are refused on the streaming path. ZIP members read with `ReadZipForward` are provisional until the directory at the end agrees with them (see [Reading a ZIP forward](#reading-a-zip-forward)). The stream stays open. |
| `ArchiveReader.ReadMsiPackageInfo` | Ordinary Windows Installer database | Authored properties, optional selected summary fields and optional inert CustomAction rows. The metadata read leaves embedded and external payloads unopened. |
| RAR5 | Stored members and version-0 compression methods 1–5, including solid groups and ordered split volumes. CRC-32 and BLAKE2sp, bounded SFX signature discovery. | Compressed members require a known unpacked size and dictionaries of at most 1 GiB (64 MiB by default). See [RAR5 reading](#rar5-reading) for the read-only profile. |
| Legacy RAR | RAR 4 archives, also behind a self-extracting module of up to 1 MiB. Unicode names, directories, symbolic links, AES-128 members and headers, archive comments and explicitly ordered volume sets. See [Legacy RAR reading](#legacy-rar-reading) for supported payloads. | Filters other than RAR's standard ones, ciphers older than AES and writing are unsupported. |
| `ArchiveReader.ReadLinuxPackageInfo` | RPM, Debian binary packages | Identity, dependencies, scripts and configuration files as inert data. Reads headers or the control archive only. See [RPM and Debian packages](#rpm-and-debian-packages). |
| `ArchiveReader.Extract` / `ExtractAsync` | ZIP, 7z, RAR5, legacy RAR, CAB, MSI, RPM, XAR, Debian and macOS installer packages (as archives, or as the files they install with `OpenPackagesAsInstalledFiles`), ar, cpio, ISO 9660, WIM, TAR (plain, .tar.gz, .tar.zst, .tar.xz, .tar.lz, .tar.lz4, .tar.bz2, .tar.Z, .tar.br), single gzip, Zstandard, xz, lzip, LZ4, bzip2, LZMA-alone, Unix compress and Brotli files | Verified extraction through a sibling staging directory. With the default `ArchiveExtractionConflict.Fail`, the destination must be absent or empty and the completed directory is published in one move; `Skip`, `Overwrite` and `OverwriteIfNewer` merge verified files into an existing folder and report kept files in `SkippedFiles`. `Progress` reports each extracted file. `ExtractAsync` reads a nonseekable stream asynchronously into private staging. Selecting a TAR, cpio or ISO 9660 link or device record fails extraction by default; `Links` and `UnsupportedMembers` change that. |
| `ArchiveReader.Entries` / `ReadFiles` for TAR | TAR, plain or compressed with gzip, Zstandard, xz, lzip, LZ4, bzip2, Unix compress or Brotli | Header checksums, numeric fields, extended headers and content bounds are verified; `ReadFiles` applies extraction path checks and returns selected regular files, `Entries` lists every member's metadata including link targets. |
| `ArchiveCodec.Compress` / `CompressAsync` / `CreateCompressionStream` | gzip, bzip2, xz, lzip, LZ4, Zstandard, Brotli | One stream from the source's current position to its end. `Compress` leaves both streams open; a compression stream closes its destination when disposed unless `leaveOpen` is true. Level, gzip file name, modification time, xz or Zstandard parts and the Zstandard seek table come from `ArchiveCompressionOptions`. Per-codec output is described in the rows below. |
| `ArchiveCodec.Decompress` / `DecompressAsync` | gzip, bzip2, xz, lzip, LZ4, Zstandard, LZMA-alone, Unix compress, Brotli | Detects the method from content; Brotli and LZMA-alone need `ArchiveDecompressionOptions.Method`. Verifies every checksum the format carries and returns `ArchiveDecompressionResult`. `Decompress` writes output as it is decoded; `DecompressAsync` writes to the destination only after the whole stream is verified. Per-codec limits are described in the rows below. |
| LZMA-alone decoding | LZMA-alone | Selected with `Method = ArchiveCompression.Lzma`. Validates one complete bounded stream in private staging before copying decoded bytes. Both streams stay open. |
| gzip codec | gzip | Concatenated members, per-member CRC-32 and length, optional header CRC; output is bounded by `MaxExpandedBytes` and charged as selected bytes; writing uses the deterministic managed Deflate encoder. |
| Zstandard decoding | Zstandard | RFC 8878 frames, concatenated and skippable frames, raw, RLE and compressed blocks, trained and raw-content dictionaries through `ArchiveDecompressionOptions.ZstandardDictionary`; content size and XXH64 checksum verified. Windows, including a single-segment frame's content size, and dictionary content are bounded by `MaxWindowBytes` (default 64 MiB); output by `MaxExpandedBytes`, charged as selected bytes. Malformed input raises `OfficeInvalidFileException` with the offset. |
| Brotli codec | Brotli | One complete RFC 7932 stream with static dictionary transforms, metadata and raw blocks. Reads enforce input, output, window, metadata and work limits, zero padding and exact EOF. No payload checksum is defined. The writer emits deterministic meta-blocks with level-selected window bits 16–20. |
| xz decoding | xz | Concatenated streams and stream padding. Blocks use LZMA2 with up to three Delta, x86, PowerPC, IA-64, ARM, ARM Thumb, SPARC, ARM64 or RISC-V filters, each reset per block. Verifies CRC-32, CRC-64 and SHA-256 checks after inverse filtering and checks block sizes, index and footer. Other check types are unsupported. Dictionaries are bounded by `MaxWindowBytes`. Output limits match Zstandard. |
| xz encoding | xz | One deterministic stream with a CRC-32 Block Check and a level-selected 64 KiB to 64 MiB LZMA2 dictionary. Nonempty input uses one Block with fixed chunk boundaries, or with `PartSize` one Block per part that records both sizes and declares the smallest power-of-two dictionary that holds the part, up to the level's (see [Parallel encoding](#parallel-encoding)). Empty input uses zero Blocks. Output is forward-only. `ArchiveFormat.TarXz` uses that writer. |
| lzip decoding | lzip | Version 1 members, concatenated; CRC-32, data size and member size verified; trailing data rejected. Dictionaries are bounded by `MaxWindowBytes`; output as for Zstandard. |
| lzip encoding | lzip | One deterministic version 1 member with a level-selected 64 KiB to 64 MiB dictionary, an end-of-stream marker and a verified trailer. Output is forward-only. `ArchiveFormat.TarLzip` uses that writer. |
| LZ4 codec | LZ4 | Modern frames, independent and linked blocks, concatenation and skippable frames, and optional block and content checksums. History is bounded to 64 KiB. Legacy framing and preset dictionary IDs are unsupported. The writer emits deterministic 64 KiB to 4 MiB blocks and a content checksum. The default and higher levels link blocks within the 64 KiB history. |
| Zstandard encoding | Zstandard | Deterministic checksummed frames with level-selected windows from 64 KiB to 8 MiB, cross-block matches, repeat offsets and data-dependent entropy tables. With `ArchiveCompressionOptions.ZstandardDictionary`, frames record the dictionary ID and start from its content, repeat offsets and tables; `ZstandardDictionary.Train` builds dictionaries with entropy tables from samples, and zstd 1.5.7 reads both the dictionaries and the frames (`OFFICEIMO_RUN_ZSTANDARD_TOOL_INTEROP=1`). With `PartSize`, each part is a run of blocks that refers to nothing in an earlier part, or with `ZstandardSeekTable` its own frame followed by a seek table (see [Parallel encoding](#parallel-encoding) and [Seekable Zstandard](#seekable-zstandard)). |
| bzip2 codec | bzip2 | Concatenated nonrandomized members with block and stream checksums. Header levels 1–9, block workspace, compressed input, decoded output and work are bounded. The writer emits one deterministic bzip2 member with a level-selected block-size digit and Huffman codebooks built from the block. `ArchiveFormat.TarBZip2` uses that writer. |
| `ArchiveRecovery.Recover` | ZIP, TAR (plain or compressed), 7z, RAR, CAB, MSI, XAR, ar, cpio, ISO 9660, WIM | Opt-in recovery into a new archive. `IncludeFile` receives normalized file and link paths once per eligible entry. With a filter, explicit directories are omitted without a callback. `ExcludedPaths` reports these omissions separately from damage. `Progress` reports written files. `ArchiveExtractionLink.Skip` omits identified links. ZIP local headers alone cannot distinguish Unix links from files. Other modes preserve representable link records without creating filesystem links. Filesystem permissions and destination conflicts do not apply. Use the format argument for ambiguous streams. ZIP and TAR scans check sizes during recovery, without an inventory phase. ZIP is scanned for local headers and keeps stored and Deflate members whose payload decodes completely and matches its CRC-32, with sizes from the local header, a ZIP64 extra field a Deflate data descriptor, or a signed Store descriptor at a record boundary. TAR is scanned for checksum-valid headers on 512-byte boundaries and keeps members whose whole body is present; a compressed TAR is decoded as far as its stream allows. Both report every skipped byte range with its reason. Other formats keep the members their own directory lists that pass verification and report the rest; an unreadable directory is an error. ZIP and TAR keep their format, the others are written as ZIP. Encrypted ZIP members, other ZIP methods, stored ZIP members sized only by an unsigned descriptor, unsafe and colliding paths, and links or special members the output cannot store are skipped. Extraction limits apply. |
| `ArchiveWriter.Create` / `Add` / `AddAsync` / `Complete` / `CompleteAsync` | ZIP, TAR (plain or compressed), 7z, CAB, ar, cpio, ISO 9660 | One writer for every archive format, chosen by `ArchiveFormat`; TAR compression comes from the format (`TarGZip`, `TarZstandard`, ...). Path writers stage beside the target and publish only when finished. An existing file is replaced by default; `FileConflict = OfficeFileConflictPolicy.Fail` refuses it, and volumes never replace files. Disposal finishes an archive that was not completed. After an `Add` or `Complete` that failed or was cancelled, it leaves the target as it was. The one exception is per-entry compression outside ZIP, whose refusal leaves the writer usable. A progress callback that throws after the archive is in place doesn't undo it. Per-entry compression (`ArchiveWriteEntry.File(..., compression)`) applies to ZIP only. `ArchiveWriteEntry.FromDirectory` lists a folder in ordinal path order and refuses links and reparse points unless asked to store symbolic links. `VolumeSize` splits a path writer's output (see [Writing volumes](#writing-volumes)). Modes and links are covered in [Unix modes and links](#unix-modes-and-links). The format rows below describe each output. |
| 7z writing (`SevenZipArchiveWriterOptions`) | 7z | Copy, LZMA or LZMA2. LZMA2 is the default. Copy stores independent streams. LZMA and LZMA2 group nonempty files in solid folders of up to `SolidBlockSize` (16 MiB) and compress the header; `Solid` and `CompressHeader` change that. Limits are 200,000 entries and 32 MiB of encoded names. Content is staged in temporary storage, so member and archive sizes are bounded by disk space and `MaxOutputBytes`. `Password` adds AES-256 to every data folder and `EncryptHeader` also encrypts the header (see [7z AES writing](#7z-aes-writing)). Unencrypted creation is reproducible. Path creation is atomic. |
| ZIP writing (`ZipArchiveWriterOptions`) | ZIP | Stored, Deflate, bzip2 (method 12), Zstandard (method 93) or XZ (method 95), with data descriptors and ZIP64 sizes and offsets. `Password` encrypts files of every method with WinZip AES-256 AE-2, or with traditional ZipCrypto when `Encryption = ZipEncryptionMethod.WeakZipCrypto`. ZipCrypto is weak, takes only nonempty ASCII passwords and is meant for programs that cannot open AES ZIPs, such as Windows Explorer. Unencrypted creation is reproducible. |
| `ArchiveEditor.Update` | ZIP, TAR (plain or compressed), 7z | Adds, removes, renames and replaces members, building the result beside the archive and replacing it only if the original is unchanged. ZIP keeps the compressed bytes of retained members, in every method the reader supports, in unsigned single-disk ZIPs with nothing but padding after the end record and comment. TAR and 7z are rewritten in the same format with member content, names, modification times and the full permission mode; TAR also keeps symbolic and hard links and each member's own pax records, extended attributes included, as stored. Owners and global pax records are not kept, and archives holding other link or special kinds, or encrypted 7z content, are refused. |
| CAB writing | CAB | One MSZIP (default) or LZX (32 KiB window) folder, up to 65,535 files, a cabinet size limit of 2,147,483,647 bytes and an uncompressed folder limit of 65,535 × 32 KiB. Relative names up to 255 UTF-8 bytes, DOS timestamps, per-frame checksums, atomic file creation. |
| ar writing | ar | Flat regular files with BSD inline names when needed. It emits no linker index. |
| cpio writing (`CpioArchiveWriterOptions`) | cpio | Regular files and directories with newc, crc or odc headers. UID and GID are fixed for reproducible output. |
| ISO 9660 writing (`Iso9660ArchiveWriterOptions`) | ISO 9660 | Deterministic Level 1 or Level 2 images with Joliet and Rock Ridge enabled by default. [ISO 9660 images](#iso-9660-images). |
| TAR writing | TAR, .tar.gz, .tar.zst, .tar.xz, .tar.lz, .tar.lz4, .tar.bz2, .tar.br | ustar headers with pax records only when needed, fixed owner, modes and times; byte-identical output across platforms and target frameworks. |

`ArchiveReaderOptions` defaults to 512 MiB input, 200,000 members, 256 MiB per member read and 1 GiB aggregate expansion. `ArchiveDecompressionOptions` for single streams defaults to 512 MiB compressed input and 1 GiB output (`MaxExpandedBytes`). A split member in RAR5 or legacy RAR counts once across its volume parts. These are logical data limits; snapshots, buffering and owned result copies add memory overhead. CAB/MSI complete member reads are available through `ArchiveReader`. Related containers can share `ArchiveOperationBudget`; lazy unverified member streams are not exposed.

| Container | Supported read profile | Boundaries |
| --- | --- | --- |
| ZIP | Single-disk archives with stored, Shrink (method 1), Reduce (methods 2–5), Implode (method 6), Deflate (method 8), Deflate64 (method 9), bzip2 (method 12), LZMA (method 14), Zstandard (method 93), XZ (method 95) or PPMd (method 98) members. Members of every method can use traditional ZipCrypto or WinZip AES (AE-1 and AE-2, 128, 192 and 256-bit keys) when `Password` is set. The [ZIP volume and prefix APIs](#split-zip-and-passive-prefixes) support qualified split sets and opt-in passive prefixes. | PKWARE strong encryption and central-directory encryption, patched data sets, reserved flag profiles, compression-level flags on stored members, other compression methods, and ambiguous directory layouts (including distant ZIP64 locators with saturated classic counts) are unsupported. Unflagged names use a matching Info-ZIP Unicode Path field (0x7075) when present, as 7-Zip and WinRAR write it, including when the legacy name is an ASCII fallback; otherwise non-ASCII names require an explicit `ZipLegacyCodePage`. Invalid flagged UTF-8 names are rejected. Reads check central-directory counts, ZIP64 coordinates, matching local metadata, exact stream framing, EOF, length, CRC-32 or AE-2 authentication, and expansion bounds. Directory members must have verified empty payloads. |
| 7z | Copy, LZMA or LZMA2, optionally followed by Delta, x86, PowerPC, IA-64, ARM, ARM Thumb, SPARC, ARM64 or RISC-V in data folders. PPMd (variant H) or Zstandard, optionally followed by the same filters. BZip2, Deflate and Deflate64 in simple one-coder data folders. BCJ2 in independent and solid data folders, with direct streams or one Copy, LZMA or LZMA2 coder per data input. The BCJ2 service stream can be direct or use LZMA2 when it is the only upstream coder. Encoded headers, UTF-16 names, numeric split volumes and opt-in prepended archives. AES payloads and headers in the profiles below. | Encrypted BCJ2 folders, external metadata, anti-items, other filter graphs, and encoded headers using BZip2, Deflate, Deflate64, PPMd, Zstandard or branch filters are unsupported. |
| ar | Ordinary System V/GNU and BSD files, including long names and the outer container of a Debian binary package, which opens as its three members by default | Linker indexes and name tables are structural metadata. Thin archives, which reference external files, are unsupported. |
| cpio | ASCII newc, crc and odc. The crc variant verifies the declared byte sum. Reads GNU/V7 binary headers with either word byte order | Links and special files remain metadata. Binary records allow up to 2,147,483,647 body bytes within caller limits. Chained archives are unsupported. [Binary header format and independent fixtures](../../Build/Archives/BinaryCpio/WIRE.md). |
| RPM | Package formats 3, 4 and 6, binary and source: the files of the cpio payload, described by the package header. | [RPM and Debian packages](#rpm-and-debian-packages). |
| Debian package | Format 2 binary packages opened with `ArchiveReaderOptions.OpenPackagesAsInstalledFiles`: the files of the data archive. | [RPM and Debian packages](#rpm-and-debian-packages). |
| XAR | `.xar` archives, and the outer container of flat macOS installer packages (`.pkg`, `.mpkg`) and of `.xip` files, with their own members | [XAR archives and macOS installer packages](#xar-archives-and-macos-installer-packages). |
| macOS installer package | Flat component and product packages opened with `ArchiveReaderOptions.OpenPackagesAsInstalledFiles`: the files of their payloads. | [XAR archives and macOS installer packages](#xar-archives-and-macos-installer-packages). |
| ISO 9660 | Single-volume images with primary and Joliet directory hierarchies, Rock Ridge metadata, ordered multi-extent files, UDF file systems and El Torito boot images. | [ISO 9660 images](#iso-9660-images). |
| WIM | One or more images, uncompressed or with XPRESS or LZX compression, and split sets (.swm) opened from all their parts. | Reading only. LZMS and solid resources (.esd) are unsupported. [Windows imaging files](#windows-imaging-files). |
| CAB | Single cabinets with Store, MSZIP and LZX. Explicitly ordered complete cabinet sets with Store, MSZIP and 32 KiB LZX, continued members, and split data frames. Both paths support passive inventory, complete member reads and grouped ordinal reads. | Set volumes are supplied by the caller. Embedded cabinet links remain inert. The set profile requires matching reserve widths and consistent continuation records. CAB Quantum, embedded MSI cabinet sets and writing spanning cabinets remain outside this profile. Reads enforce entry, folder and work limits and check available checksums. |
| TAR | POSIX ustar and pax (`x`, `g`), GNU (`L`, `K`, base-256 numbers, `D` directories) and v7 headers; regular files, directories, symbolic and hard links and device records; gzip, Zstandard, xz, lzip, LZ4, bzip2 or Unix compress wrapping, detected from content, with Zstandard, xz, lzip, bzip2 and Unix compress windows, block capacities or dictionary workspace bounded by `MaxWindowBytes`. Brotli wrapping is selected by source name. Reads GNU sparse PAX 0.0, 0.1 and 1.0 and old GNU sparse (`S`) members. Only the pax keys that name, size, date or map a member are decoded as text; other values can hold any bytes. `hdrcharset=BINARY` is accepted. `TarLegacyCodePage` names the code page of names and link targets that are not valid UTF-8 | Multi-volume (`M`, `N`) and unknown member types are rejected, as are non-UTF-8 names without `TarLegacyCodePage` and pax `hdrcharset` values other than UTF-8 and BINARY. Duplicate member names are collisions, not later-member updates. A lone zero block or EOF at a header boundary ends the archive |
| gzip | RFC 1952 Deflate members, concatenated members, FEXTRA, FNAME, FCOMMENT and FHCRC | Other compression methods, reserved flags and non-zero trailing data are rejected |
| Brotli | `.br` and `.tar.br` select the decoder by name, or set `ArchiveDecompressionOptions.Method` to `Brotli` for `ArchiveCodec.Decompress`. A `.br` represents one file. A `.tar.br` must contain TAR. | Standard windows from 10 through 24 bits. Large-window Brotli, concatenation and trailing bytes are rejected. Verified reads report structure. |
| bzip2 | One or more complete BZh1–9 members for a standalone file or TAR wrapper. One complete member per ZIP method 12 record or 7z BZip2 folder. | Legacy randomized blocks are unsupported and raise `NotSupportedException`. Extra packed bytes after the applicable stream are rejected. Standalone decoding admits padding bits in the last byte, with strict byte boundaries between members. See the [wire specification and reference evidence](../../Docs/officeimo.bzip2-wire-specification.md). |
| LZMA-alone | One complete LZMA1 stream with a known decoded size or an end marker for unknown size. A case-insensitive `.lzma` suffix selects a single file for path inspection or named extraction. | Known sizes permit either finish mode. All streams require exact range completion and EOF. Trailing bytes and concatenation are rejected. A `.tar.lzma` input yields one `.tar` file. No checksum is declared. |
| Unix compress | One .Z stream with width 9–16, block or non-block LZW, width-group alignment, dictionary growth and CLEAR resets. `ArchiveCodec.Decompress` reports the decoded byte count in `Length`. | Width-9 streams after the table fills are ambiguous across native tools and are rejected. The codec has no checksum. Dictionary and phrase workspace are bounded by `MaxWindowBytes` (eight bytes per declared code slot). See the [wire brief and native replay](../../Build/Archives/UnixCompress/WIRE.md). |
| MSI | Ordinary installer database CFB; schema-driven strings and Directory, Component, File and Media tables; embedded complete cabinets; passive File-row and raw storage-stream inventory. Damaged compound headers, FAT, DIFAT and mini FAT chains, directory entries and unowned allocations raise `OfficeInvalidFileException` with the byte offset of the bad field, sector pointer or directory entry | External cabinets and loose source rows are inventory-only and never opened; transforms, patches and action-dependent installation layouts are unsupported; no Installer actions, conditions or properties are executed |

GNU sparse PAX reads expose the effective name and logical length. The reader checks the full region map against the physical TAR body, including in-body map padding in version 1.0. Inspection reports the physical body length for plain TAR. Reading and extraction expand holes as zero bytes under the existing logical output limits. Extraction writes the restored bytes to regular files, including the zero-filled gaps. The managed reader admits up to 262,144 map regions per file within the configured TAR metadata limit. [Wire format and independent fixtures](../../Build/Archives/TarSparse/TAR-SPARSE-WIRE.md).

Passive inspection preserves raw names and source ordinals, declared sizes, compression parameters, shared-folder compressed/expanded sizes and unsupported-source diagnostics. MSI File rows retain original identifiers, short/long FileName fields, sequences and raw cabinet references; aliases remain separate. Authored target paths are assembled under finite length/depth limits without applying extraction path-safety or collision rules. Every embedded compressed File mapping must match its CAB name, declared size and sequence. Raw storage streams retain MSI's encoded compound names and directory traversal order, including inert Binary content. Inspection never evaluates actions or reads external source paths or URLs.

ZIP, plain TAR, CAB, MSI, 7z, RAR5, XAR, ar, cpio, ISO 9660 and WIM inventory validates directory structure and declared member bounds without decoding file payloads. Compressed TAR and standalone-wrapper inventory decodes the stream and checks available wrapper checksums. `CanRead` describes supported source and codec features. `OpenRead` uses the managed CAB decoder to verify a complete containing folder and member before returning any bytes. `OpenStorageStream` returns a complete raw MSI stream without interpreting it. `FolderFrameCount` and `FolderChecksumFrameCount` retain the total frames and nonzero checksum declarations. A successful member read checks the nonzero checksums for corruption. Both APIs return complete read-only streams owned by the caller and independent of inspection disposal.

`ReadMembers` returns an atomic batch of complete read-only member streams in requested ordinal order. It decodes each selected cabinet/folder pair once, copies only selected members, and never coalesces raw names or MSI aliases. Ordinals must be distinct. Unsupported selections, selected-payload size and aggregate remaining expansion are checked before any decoding. A failed or canceled read exposes no partial result. The explicit selected-byte cap bounds retained batch payload. Inspection expansion and work budgets bound complete selected folders and processed frames. Batch totals report selected payload bytes, decoded folder bytes including unselected members and gaps, and charged processing-work units. CAB/MSI decode through bounded codec history and frame scratch while retaining selected payloads. A 7z read decodes the complete containing folder through its codec history and holds only the selected payloads. There is no decoded-folder cache between calls. Batch disposal closes its streams and empties its member collection. Inventory records and totals are detached metadata.

`PlanRead` is passive and detached. It applies the grouped selection's ordinal and supported-source rules, sums complete selected member sizes and deduplicates CAB, MSI and 7z folder costs. It reports compressed payload bytes, full decoded bytes, canonical work charges and CAB folder/frame counts without payload reads, checksum checks or budget reservations. Its work cost is a lower bound for 7z, ZIP bzip2, LZMA, Zstandard or XZ, and compressed RAR5. Decoders charge additional work as they discover model resets, compressed blocks or filters. The actual read can fail a remaining quota. ZIP compressed totals exclude headers; CAB totals include every payload in each selected folder. No memory, elapsed-time or exact-I/O estimate is implied.

CAB Store, MSZIP and LZX decode incrementally through one shared core path for inspection, grouped reads and extraction. MSZIP uses a rolling 32 KiB dictionary and reusable frame buffer. LZX retains an untranslated circular history window, capped at its configured 32 KiB–2 MiB size and reduced for small folders, with a separate translated output frame. E8 translation uses absolute folder offsets and never changes future dictionary history. Selected ranges can cross frames or overlap; each authored member remains independent. Complete folder checksums, frame boundaries and final LZX block/padding are verified before selected results escape. Excluded extraction folders are still decoded and charged without retaining their expansion.

For cabinet sets, the volume overloads of `ArchiveReader.Open` and `ArchiveReader.Extract` snapshot each part independently and leave it open. `MaxInputBytes` and `MaxCabinetCount` apply across the supplied set. Inventory and planning count logical members and decoder frames once. The directory budget counts every physical folder, file record and data fragment. A split frame uses one bounded join buffer, and verification checks each nonzero physical checksum. Extraction retains selected payloads for at most one logical folder at a time and publishes the completed staging directory after all folders verify.

ZIP inspection preserves duplicate and unsafe raw paths without writing them. Supported ZIP members use the same local-header, length, exact framing and CRC verification as strict reading and extraction. Unsupported methods and flags remain visible with `ZIP_COMPRESSION` and `ZIP_FLAGS` diagnostics. A member's time comes from its NTFS (0x000A) or extended timestamp (0x5455) field in UTC, and otherwise from the DOS fields in the host's local zone. Listing, traversal, extraction, editing and recovery use the same time, which comes from the central directory; recovery uses the local header for a member that the directory no longer lists. A UTC time that only the local header has isn't listed, but `OverwriteIfNewer` takes it into account. Zero padding of one to three bytes in the local extra field, as `zipalign` writes, is accepted.

### Split ZIP and passive prefixes

The volume overloads of `ArchiveReader.Open` and `ArchiveReader.Extract` take explicitly ordered ZIP paths or streams. Pass true split sets as `.z01`, `.z02` through the final `.zip`, and byte-sliced sets in `.zip.001`, `.zip.002` order. Input is snapshotted under one aggregate limit, capped at 1,024 parts, and spills to private storage above 8 MiB. True split reads validate each disk address, including exact ZIP64 replacements for member offsets and disk numbers. Payloads and signed classic descriptors may span parts. Unencrypted Stored and Deflate members also support unsigned classic and signed or unsigned ZIP64 descriptors ending at the next record across one seam. Local and central headers stay within one disk. The fixed ZIP64 end record may start on a previous disk and cross a disk boundary. The locator and classic end record stay together on the final disk. See the [split ZIP64 evidence](../../Build/Archives/ZipVolumePrefix/ZIP64-SPLIT-SUPPLEMENT.md). Byte-sliced sets use one logical address space. The ZIP metadata carries no physical slice count, so verified member reads check decoded length, completion and CRC-32, or WinZip AE-2 authentication when the member uses AE-2. The stream overloads of `OpenVolumes` and `ExtractVolumes` read seekable parts of every format from the beginning and restore their positions on success or failure. Nonseekable parts are consumed from their current positions. All parts stay open. With `MaxPrefixBytes` or `MaxPrefixBytes` set, the format of a volume set is also detected from a 7z or ZIP signature that starts within that many leading bytes.

Set `MaxPrefixBytes` to opt into passive single-disk ZIP prefixes. Classic ZIP offsets may count the whole prefix or omit it consistently. The qualified fixed ZIP64 tail allows prefix-inclusive offsets or uniformly prefix-relative locator, directory and member offsets, including offsets above 4 GiB. Members must use unencrypted Stored or Deflate with complete local sizes and no descriptors. See the [absolute](../../Build/Archives/ZipVolumePrefix/ZIP64-PASSIVE-PREFIX.md) and [relative](../../Build/Archives/ZipVolumePrefix/RELATIVE-ZIP64-WIRE.md) evidence. The input snapshot includes the opaque prefix bytes. The reader requires a unique fully validated directory. `MaxMetadataBytes` bounds directory and local records examined across candidates for explicit volume reads and opt-in prefix scans. The standard ZIP profile is the default. See the [wire specification and independent fixtures](../../Build/Archives/ZipVolumePrefix/EVIDENCE.md) for additional scope limits.

ZIP Deflate64 reads one complete raw stream inside the member's compressed extent. `MaxWindowBytes` bounds its effective history, up to 64 KiB. Deflate and Deflate64 accept the same compression-level hints. For Deflate64 data descriptors, the declared member sizes select classic or ZIP64 width. The optional signature is resolved against the expected CRC and sizes. ZIP writing and editing use the supported profiles in the API table.
The descriptor ends exactly at the next physical local header or central directory. Gaps after Deflate64 descriptors are unsupported.
The [ZIP Deflate64 wire specification and replay](../../Build/Archives/ZipDeflate64/README.md) cover native archives, descriptor widths and exact packed completion.

ZIP LZMA and LZMA-alone share the managed LZMA1 decoder. An empty member that bsdtar stored as a bare end marker is accepted. ZIP general-purpose bit 1 requires the end marker when set and forbids it when clear. ZIP method 14 supports five property bytes and signed or unsigned data descriptors ending at the next local header or central directory. Declared ZIP64 sizes require a wide descriptor. ZIP64 used only for the local-header offset accepts either width when the descriptor CRC, sizes and record boundary agree. The dictionary is at least 4 KiB and at most the lower of `MaxWindowBytes` (64 MiB by default) and the managed 512 MiB ceiling. Decoding also charges model and history work. See the [wire evidence and replay](../../Build/Archives/LzmaContainers/README.md).

Input is snapshotted within `MaxInputBytes`. Stream-backed input above 64 MiB uses private temporary storage. Reader traversal borrows its existing immutable snapshot for ZIP, 7z, RAR5 and TAR/codec formats. ZIP inventory is not restricted by an Int32 input-array ceiling. CAB/MSI input and complete in-memory member reads retain Int32 managed-array bounds. `OpenRead` returns ar, ISO 9660 and UDF members, files of macOS installer packages, cpio members without a byte-sum checksum and members of an uncompressed TAR (other than sparse ones) as seekable views of the snapshot, so their size is bounded only by `MaxEntryBytes`, not by memory or `MaxTemporaryBytes`. The view stays readable after the reader is disposed and releases the snapshot when it is closed. Metadata and declared member/folder totals are bounded at inventory time. A shared directory budget counts CAB folders, CFFILE records and CFDATA records across embedded cabinets, while the compound reader separately retains finite slot/stream limits. Subsequent reads share cumulative decoded-folder/raw-stream bytes and CAB work limits; repeated `OpenRead` calls charge their full folder again, while a batch charges each selected folder once. Attempted decode failures keep their folder charge; frame work reports only the charges reached before failure. Seekable inputs are read from the beginning and restored; nonseekable inputs are consumed from the current position and left open. Opening cancellation applies to snapshot creation; each later read has its own token. Disposing a session prevents further reads and releases its snapshot and indexes.

CAB dates are local times without a zone and are read in the host's zone. CAB member names support ASCII or explicitly flagged UTF-8, with at most 256 encoded bytes in the container. Extracted path segments are separately limited to 255 UTF-8 bytes and 255 characters for portable filesystem output, before selection or staging writes. Unflagged names containing non-ASCII bytes fail explicitly because the container does not identify the producer's locale. Unsupported CAB compression raises `NotSupportedException` for reads and extraction and remains visible with diagnostic codes in passive inventory. Continuation and unsupported filename-encoding profiles raise `NotSupportedException` while opening. Corrupt or unsafe extraction content raises `InvalidDataException`.

ZIP central-directory digital-signature records are accepted as opaque metadata, including in empty archives. Extraction does not authenticate those signatures. Stored members must declare equal compressed and uncompressed sizes, including excluded members. A self-consistent end record nested in another end record's comment is an ambiguous layout and is rejected.

MSI strings support two- and three-byte references, extended lengths, nullable 16-/32-bit integers and authored short/long names. During filesystem extraction, Directory and File target names remove trailing ASCII spaces and dots before portable validation, `IncludeFile` and collision checks. A directory `.` keeps its parent meaning; names that normalize entirely away remain invalid. Before splitting or normalization, long target names are limited to 255 characters, short/long pairs to 511, and complete target/source directory definitions to 1,023, even under an unbounded authored schema. Metadata schemas determine field widths: older and newer packages can use different `Media.LastSequence` widths. Unsupported code pages fail explicitly. Code page zero accepts ASCII deterministically rather than inheriting a host locale.

On .NET 8/10, legacy string decoding uses the runtime code-page provider directly without registering it globally. The portable netstandard2.0 assembly includes OfficeIMO.Core's supported single-byte fallback encodings (1250, 1252, 437, 850 and Mac Roman); additional encodings depend on the host's available strict .NET decoder. UTF-8 is supported on every target. .NET Framework supplies its installed code-page support.

MSI CAB member keys must match authored File-table identifiers exactly, including case. File-table identifiers must remain unique without case sensitivity. Directory identifiers, references and embedded cabinet stream names preserve their case-sensitive MSI identity. Media sequence ranges follow `DiskId` order. Filename case is preserved. The extractor does not reproduce an installation: feature selection, registry state, transforms, custom actions and environment folder properties do not alter the extracted payload.

MSI source compression uses bit 1 of the Word Count Summary property (`PID_WORDCOUNT`, default zero when absent). File attributes `0x4000` and `0x2000` override it as compressed and noncompressed respectively; setting both is invalid. During extraction, a loose source row raises `NotSupportedException` even when filtered out. Every embedded CFFILE length must match its FileSize before payload selection; this check does not retain excluded singleton payloads.

Distinct MSI File identifiers may alias one target only when normalized parent directory spelling is identical and normalized filenames are identical or differ solely by ASCII letter case. All aliases must declare the same length, and their actual payloads are compared byte for byte, including excluded files and aliases spanning cabinets. The logical path is the ordinal-smallest normalized path across the complete alias group; it is selected and reported once. Directories whose installed spelling matches merge; conflicting files still fail. Different bytes, directory-case changes and Unicode-normalization aliases remain invalid. An ordinary CAB still rejects all output-path collisions and retains strict portable names. Source File identifiers remain authoritative for cabinet member mapping, while extraction reports installed target spelling without simulating which component Windows Installer would install.

MSI directory depth counts the root and directories authored as `.`, including directories with no payload files. Cached ancestors retain their complete depth. Output segment and path-length bounds are checked before a resolved directory prefix is assembled or cached.

MSI compound storage is indexed once per extraction. Embedded cabinet input bytes, members, decoded bytes and decompression work share aggregate limits. `MaxCabinetCount` defaults to 256 and includes cabinets whose mapped files are empty or excluded by `IncludeFile`.

CAB extraction reserves the aggregate selected-member byte allowance after directory validation and filtering, before any containing folder is decoded. A selection quota refusal consumes no expansion or frame work.

Alias coalescing does not reduce source resource charges: every File row counts toward entry limits, every selected or compared alias contributes its declared length to the aggregate retained-content bound, and all cabinet members and folder bytes still count. A representative comparison file is kept outside the output staging tree until its complete group is verified, then removed. Published file count and TotalBytes include each selected logical target once.

`MaxDecompressionWorkBytes` defaults to 2 GiB independently of the 1 GiB expanded-content default. Every Store, MSZIP or LZX CFDATA frame consumes `max(32768, 8 + reserveBytes + compressedBytes, expandedBytes + msZipDictionaryBytes)` work bytes before checksum processing, decoder buffers or decoding. `msZipDictionaryBytes` is the preceding folder history, capped at 32 KiB, and is zero for other codecs. Repeated folders, folder gaps and filtered files still consume this shared budget; zero-frame cabinets do not. Exceeding it raises `OfficeLimitExceededException` for `MaxDecompressionWorkBytes`, retaining the native `CAB_WORK_LIMIT` failure in `InnerException`. These units bound frame processing and replay rather than exact CPU time, and increasing the limit permits more work on hostile inputs.

Extraction leaves `.` segments out of names. By default it checks names for absolute paths, traversal, alternate data streams, reserved Windows device names, invalid portable segments, case/Unicode collisions outside the verified MSI filename-alias profile, and file/directory conflicts. The destination, staging directory, alias-comparison directory and paths within these controlled directories must not be symbolic links or reparse points. Caller-selected parent directories and read-only input paths may traverse operating-system or caller-owned links. Existing files are not overwritten unless `FileConflict` is `Overwrite` or `OverwriteIfNewer`. Atomic publication uses a same-parent directory move; callers must coordinate access to the destination and its parent during extraction.

`ArchiveExtractionOptions.UnsupportedMembers` can be set to `Skip` or `Rename` for archives with names the destination cannot hold. Both apply the rules of the extracting platform:

| Rule | Windows | macOS | Linux and other Unix |
| --- | --- | --- | --- |
| Same path | Ignores case and Unicode normalization | Ignores case and Unicode normalization, also on case-sensitive volumes | Exact |
| Names not allowed | Device names, `< > : " \| ? *`, control characters, trailing dot or space, more than 255 UTF-8 bytes | More than 255 UTF-8 bytes | More than 255 UTF-8 bytes |
| Device, FIFO and socket records | Left out | Left out | Left out |

The first selected member to use a path keeps it. Folders whose names differ only by case become one folder where the table ignores case. Folders that only share a replacement name stay separate, so `a_b` and `a:b` become `a_b` and `a_b (2)` on Windows. `Skip` leaves the other members out. `Rename` replaces characters with `_`, adds `_` to device names, shortens long names and numbers repeated names, as in `readme (2).txt`. `AdjustedMembers` lists every member that was left out or moved. Created links point at the first member extracted for the path they name, under its final name. A symbolic link can also mean a folder. Links to a path whose members were all left out are left out too. A symbolic link target such as `x/file` or `x/../file` that runs through another link is never redirected: it is refused when that link is created and left out when it is not. Link checks run on the final paths. They ignore case and Unicode normalization, except when Linux extracts into a new or empty folder, where the links are checked again on disk before anything is published. Absolute paths, drive paths and `.` or `..` segments fail the extraction under every policy. MSI extraction and `ArchiveRecovery` always use the default rules.

Extraction qualification covers Windows administrative-template MSI payload profiles and Microsoft Edge CAB payloads. Public inspection and grouped-read proof compares makecab-produced LZX cabinets byte for byte with their independent original OneNote fixtures. A solid-folder selection returns separate duplicate-name payloads under one folder/frame allowance that rejects the corresponding repeated single-member reads. Managed fixtures also cover selected-byte refusal, checksum/work failures, source order, selective unsupported-folder coverage and detached stream lifetimes. MSI inspection proof includes synthetic ordinary-database fixtures for embedded payload mapping, raw streams, external/loose-source diagnostics and limits. The packed consumer also qualifies the official 7-Zip 26.04 x64 MSI: all 106 selected payload hashes and published extraction hashes match an independent 7-Zip extraction on macOS. This is native-producer input evidence, not Windows Installer execution. It does not imply compatibility with every MSI or LZX cabinet producer. Runtime package availability and source qualification are separate release states.

Resource exhaustion is a public `OfficeLimitExceededException` (`Owner = "archives"`), with the exact limit identity and effective maximum. Configured byte, count, metadata, path and work bounds are separate from corruption. Fixed managed array and MSI compound directory/stream ceilings use the same resource contract; reduced remaining native allowances retain their actual maximum. Native failure codes remain available through `InnerException`; callers must not classify quotas by message text. Malformed declarations, unsafe paths, failed checksums and inconsistent MSI mappings raise `OfficeInvalidFileException`, and unsupported profiles retain `NotSupportedException`. No partial batch is returned; extraction removes its staging output on a quota failure.


Raw MSI stream read admission checks local bounds and reserves shared selected, expanded and work charges together before opening the source. A preflight refusal consumes no read bytes; failures after admission retain their charges.

Shared operation limits and resource reports follow the [public budget contract](README.md#verify-copy-and-budget-related-containers). Copying uses bounded transfer buffers and a complete private decoded file. MaxTemporaryBytes (default 256 MiB) covers the peak combined size of the output file and the active folder's BCJ2 intermediate files, for both CopyTo and staged grouped reads. Their declared sizes are admitted before staging. CAB, MSI and 7z verify their complete containing folder. In-memory read APIs and input snapshots retain their documented array bounds. ZIP input spills above 64 MiB. Folder decoding uses bounded frame/history state. `CopyTo` protects a destination from integrity failures, while final-copy cancellation or I/O failure requires caller rollback. Apart from the in-place stored-member views above, no hard peak-memory, unlimited-size or lazy-stream claim follows from these APIs.

The checked-in independent ZIP corpus includes 7-Zip 26.04 UTF-8 and unflagged UTF-8 names, CPython CP1250 names, and CPython streaming classic and ZIP64 descriptors with original public-domain payloads. The producer manifest records hashes and encoding policies. Native Windows Explorer production of Polish filenames remains a separate acceptance check; a synthetic CP1250 regression or macOS 7-Zip run does not establish it. The opt-in package consumer also supports comparing ordinary MSI member bytes with an independent extracted payload directory and makecab LZX members with their original files.

A pinned Windows-labelled ZIP from the .NET runtime-assets corpus passes complete verification and byte/hash comparison for all four members on macOS. Its producer version is unspecified and its ASCII names do not qualify Windows Explorer Polish-name behavior. Packed consumer runs cover .NET 8 and 10 on macOS and Windows. The Windows net472 consumer runs on .NET Framework 4.8.9345.0; an installed .NET Framework 4.7.2 runtime has not been exercised. Each Windows target passes the five independent ZIP cases, all 106 pinned native MSI payload comparisons and native makecab verified copying. Windows Shell production of the Polish-name fixture remains unqualified and is an opt-in run on a suitable Windows machine, separate from required runtime CI and interactive Explorer UI acceptance. Reproducible run inputs and qualification boundaries are recorded under [Build/Archives](../../Build/Archives/README.md).

ZIP, TAR and gzip writing use a managed Deflate encoder (hash chains with lazy matching; each block takes the smallest of dynamic Huffman, fixed Huffman and stored encodings) instead of the runtime's zlib, whose output differs between .NET versions and operating systems. Against zlib-ng in .NET 10 on representative payloads, the encoder is about as fast or faster at the default level with output within 0.8 points of zlib's ratio, and its Fastest level compresses 5 to 12 points smaller than zlib's; decoding runs at 0.58 to 0.75 times zlib's speed on inputs of 4 MiB and up (see the [Deflate measurement](../../Build/Archives/DeflateZlib/README.md)). Tests pin the SHA-256 of reference ZIP, TAR and .tar.gz archives on .NET 8 and .NET 10, and an opt-in check (`OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP=1`) runs `unzip -t`, CPython `zipfile`, `tar -tvf`/`tar -xOf` and `gzip -t` against the output, and `xz`, `bzip2` and `lz4` against the standalone codec output; all of those tools must be on `PATH`. The checked-in independent TAR corpus covers bsdtar 3.5.3 ustar and pax (.tar.gz) archives with long and NFD Unicode names and symbolic links, CPython 3.9.6 GNU-format archives with `././@LongLink` names and hard links, and a two-member Apple gzip file; `Fixtures/IndependentTar/manifest.json` records producers, commands and hashes. GNU tar 1.35, bsdtar 3.5.3 and CPython 3.9.6 GNU-format archives of an 8 GiB + 12,345-byte member, whose size only fits a base-256 field, are listed and read in place past 4 and 8 GiB; the three producers write identical bytes, and `Fixtures/IndependentTarBase256` keeps the parts around the zero-filled data with each archive's length and SHA-256.


## Reading a ZIP forward

| Question | With `ReadZipForward` |
| --- | --- |
| What is used before the directory | The local header, to find and check one member. It must have a size, or be unencrypted Deflate followed by a data descriptor whose sizes match the decoded data and which ends where the next record starts. Directory records without content are accepted either way. |
| What is refused while reading | Stored, encrypted and other non-Deflate members with a data descriptor, masked local headers and data between members, as `NotSupportedException`. Damaged headers, descriptors, content and checksums, as `OfficeInvalidFileException`. |
| What is checked at the end | The directory and end records, with the scan that `Open` uses. The directory must start right after the last member and list exactly the members read: same positions, names, flags, methods, checksums, sizes and AES settings. |
| What only the directory knows | Symbolic links: the archive is refused at the end. Unix mode: `UnixMode` stays null. The modification time comes from the local header and is not compared. |
| How to tell | `ArchiveStreamEntry.IsProvisional` becomes false for all members when the check has passed. An exception or an enumeration that stops early leaves it true. |
| Storage | One member's compressed and decoded data, plus the directory, each in memory up to 8 MiB and then in a private temporary file. `MaxInputBytes` bounds the compressed part, and `MaxEntryBytes` the decoded part, which stays in memory when it is larger than `MaxTemporaryBytes`, as in `OpenRead`. `MaxCompressionRatio` compares with the whole archive, so when a member exceeds it, the input after the member is read ahead and kept the same way until the ratio is met or the archive ends. Finding the end of a member with a data descriptor decodes it once more, which counts as decompression work. Memory grows by a small record per member. |

An archive with exactly 65,535 members and no ZIP64 record is also refused at the end, because that check needs bytes that have gone by.

## RPM and Debian packages

| | RPM | Debian (.deb) |
| --- | --- | --- |
| Opening | Detected from content as `ArchiveFormat.Rpm` | `ArchiveFormat.Ar` with the package's own members by default; `ArchiveFormat.Deb` with `OpenPackagesAsInstalledFiles` |
| Payload compression | gzip, bzip2, xz, LZMA, Zstandard or none | gzip, xz, Zstandard, bzip2, LZMA or none; the control archive accepts the same set |
| File properties | Mode, owner and group names, modification time, link target and size from the header | As recorded in the data TAR |
| File digests | MD5, SHA-1, SHA-256, SHA-384 and SHA-512; SHA3-256 and SHA3-512 where the platform provides them | MD5 from `md5sums`, for the files it lists |
| Package digests | Header, payload, decompressed payload, and the older MD5 over header and payload | None declared by the format |
| Signatures | Reported by `IsSigned`, never verified | None read |

File digests are checked whenever a file's content is read, by `Verify` and by extraction, and `ArchiveIntegrityChecks.Digest` marks
the members they covered. Opening an RPM decompresses its payload once and checks every package digest first, so a
package that fails one does not open. A file that only disagrees with its own digest is found when it is read or verified. The
decompressed payload is kept in private staging like a compressed TAR, bounded by `MaxExpandedBytes` and not by
`MaxTemporaryBytes`. `ReadLinuxPackageInfo` checks only the digests of the header. A digest whose algorithm the platform
lacks is not checked.

Digests detect damage. They do not show who made a package, because anyone who changes a package can change them too. OpenPGP
signatures are never verified: nothing in this library says that a package is authentic.

- Scripts, triggers and Debian control files are returned as data and never run. Extraction writes a package's files only.
- Files that an RPM marks as ghosts are not in its payload and are not listed. Any other file missing from a binary package's payload
  makes the package invalid. A source package may omit sources.
- Payload records that only number their files, used for files above 4 GiB and by format 6, are supported. The published format
  leaves their padding and the placement of hard-linked content open; the reader applies the rules of ordinary SVR4 cpio.
- Delta RPMs, RPM formats before 3, and Debian formats other than 2 raise `NotSupportedException`.
- `MaxMetadataBytes` bounds RPM headers and the decompressed Debian control archive.
- Published packages were read in full: three binary RPMs from different generations (gzip, xz and Zstandard payloads), one source
  RPM and two Debian packages. Every file matched bsdtar's output, and every declared digest matched. The RPM test files are built
  from the published format and cross-read with bsdtar; one test .deb was made by dpkg-deb.

## XAR archives and macOS installer packages

A flat installer package is a XAR archive. It opens as `ArchiveFormat.Xar` with its own members: `PackageInfo` or `Distribution`,
`Bom`, `Scripts` and `Payload`. With `OpenPackagesAsInstalledFiles` it opens as `ArchiveFormat.Pkg` with the files its payloads install.
Other XAR archives are not affected by the option.

| | XAR | Installer package |
| --- | --- | --- |
| Compression | None, zlib (named gzip in the format), bzip2, xz and LZMA for each member | Payloads that are cpio archives, plain or compressed with gzip, bzip2, xz or pbzx (chunks of xz or stored data) |
| File properties | Mode, owner, group, modification, access and change times, link target | Mode, numeric owner and group, modification time, link target |
| Checksums | The table of contents, and the stored and the decoded data of each member: MD5, SHA-1, SHA-256 and SHA-512 | The checksums of the payload member, checked before the package opens |
| Signatures | Neither reported nor verified | Neither reported nor verified |

- An archive whose table of contents does not match its checksum does not open. Member checksums are checked whenever content is
  read, by `Verify` and by extraction. A checksum whose algorithm the platform lacks is not checked. Checksums detect damage and
  do not show who made a package.
- The table of contents is XML from the archive. Document types are refused, nothing outside the file is read, `MaxMetadataBytes`
  bounds its decoded size and `MaxPathDepth` the nesting of folders.
- A component package lists its files from the package root. In a product package, which can hold several components, the files of each
  are below that component's folder, such as `tools.pkg/usr/local/bin/tool`. The install location is not applied; it is in `PackageInfo`.
- Opening a package decompresses its payloads once into private staging bounded by `MaxExpandedBytes`, not by `MaxTemporaryBytes`.
- Payloads store extended attributes as a `._name` file beside `name`. These entries have `IsAssociatedFile` set and are not extracted.
- Files above 8 GiB in a `LargeSegmentedPayload`, which are split into several records, are listed and read as one file.
- Scripts are never run. Read them as XAR members, without `OpenPackagesAsInstalledFiles`.
- A member with another encoding is listed with the diagnostic `XAR_ENCODING`. Extended attributes of XAR members, device numbers and the
  checksums in `Bom` are not reported. The contents of a `.xip` stay packed: it lists its `Content` and `Metadata` members.
- Payloads compressed with LZFSE raise `NotSupportedException`. pkgbuild writes them when the minimum system version is macOS 27.
  Installer packages that are folders rather than files are not archives and cannot be opened.
- Packages made by pkgbuild and productbuild and archives made by xar match `pkgutil --expand-full` and `xar -x`: names, content,
  modes and link targets. pkgutil does not join the records of a file above 8 GiB, so an 8.4 GiB one was compared with its source. The macOS xar tool does not write LZMA or xz members, so those were checked only with archives built for the tests.

## ISO 9660 images

Images use 2048-byte sectors. The reader recognizes the volume descriptor at sector
16 and accepts 512-, 1024- and 2048-byte logical blocks. It validates both path
table byte orders, directory extents, multi-extent chains and SUSP continuation
areas before exposing member ordinals. Shared file extents across filename views
and Rock Ridge hard-link records can refer to the same payload. Partial overlaps,
out-of-volume allocations and directory or continuation cycles fail with the
format and input byte offset. The standard input, entry, metadata, path depth,
path length, expansion and work limits apply. Verified copies check the complete
ordered sections and byte count. ISO 9660 supplies no payload checksum.

Rock Ridge UTF-8 alternate names take precedence. Where a Rock Ridge record has
no alternate name, the reader uses an unambiguous corresponding Joliet name or
falls back to the primary identifier. Joliet recognizes the three UCS-2 escape
sequences. The default `;1` file version suffix is omitted from member paths.
Rock Ridge exposes POSIX modes, link counts, owner and group IDs, timestamps,
symbolic and hard-link targets, and device numbers. Relocated directories appear
at their logical paths. Links and devices are inert inventory records. Selecting
them for extraction fails through the same staging policy as TAR. Associated
files are readable by ordinal and omitted from path-based extraction. Zisofs (`ZF`) and Rock Ridge sparse files are reported as unsupported
members. Interleaving, extended attribute records and multi-volume sets are
unsupported. Hybrid HFS is out of scope. Where macOS stores a symbolic link's
target as the link's content instead of an SL entry, the reader takes the target
from that content.

When the volume recognition sequence declares NSR02 or NSR03, the reader reads
the UDF file system (ECMA-167 under the OSTA UDF profile, revisions 1.02 to 2.01),
including UDF-only images with no ISO 9660 descriptors. In a hybrid image UDF
takes precedence, because it carries full Unicode names, POSIX permissions and
members above 4 GiB. It validates descriptor tag checksums, CRCs and locations,
the volume and partition descriptors, file entries, allocation extent chains and
file identifiers, and rejects directory cycles and out-of-partition extents.
Short, long and embedded allocation descriptors are supported, and unrecorded
extents read as zeros. Files sharing one file entry are reported as hard links.
Symbolic link targets are read from ECMA-167 path components, or from UTF-8 text
as the macOS writer stores them. Sparable, virtual and metadata partitions,
extended allocation descriptors, ICB strategy 4096 and named streams are
unsupported; a hybrid image with one of those keeps its ISO 9660 tree.

An El Torito boot record adds the boot images its catalog lists, from the initial
entry and every section entry, under a `[BOOT]` folder (`[BOOT]~1` when the image
already has a `[BOOT]` path). Names give the entry number, platform and emulation,
such as `[BOOT]/1-BIOS-NoEmulation.img`. No-emulation images are the declared
virtual sector count times 512 bytes, floppy images have their standard size, and
a hard-disk image ends where its MBR partition ends. Boot images are read-only
views of the disc and may overlap files in the tree.

The writer emits regular files and directories, including explicit empty ones.
It assigns collision-free primary identifiers, writes both L and M path tables,
and uses Joliet for UCS-2 names and Rock Ridge for original UTF-8 names. Level 1
uses 8.3 file aliases. Level 2 allows up to 30 characters across the filename and
extension. The primary hierarchy supports seven directory levels below the root,
and encoded paths are limited to 240 bytes. Each file must be smaller than 4 GiB.
The volume timestamp defaults to the Unix epoch. Entry timestamps come from
`Timestamp`, the entry's own time, or the epoch, using the shared writer options.
The writer stores fixed POSIX ownership, each entry's mode, and symbolic links as Rock Ridge `SL` records.

The wire profiles follow [ECMA-119](https://ecma-international.org/publications-and-standards/standards/ecma-119/),
the [Joliet specification](https://pismotec.com/cfs/jolspec.html), and the
[IEEE P1281 SUSP and P1282 RRIP drafts](https://rsync.osuosl.org/pub/netwinder/devteam/andrewm/udf/docs/).

The fixture manifest records file hashes and expected members for Apple's
`hdiutil` and `bsdtar`. The interop test reads written images with `bsdtar` and
mounts them read-only with `hdiutil` on macOS. [Fixture generator](../../Build/Archives/New-IsoFixtures.ps1).

## Windows imaging files

The reader follows Microsoft's *Windows Imaging File Format (WIM)* paper, with XPRESS
as described in [\[MS-XCA\]](https://learn.microsoft.com/openspecs/windows_protocols/ms-xca/)
and LZX in [\[MS-PATCH\]](https://learn.microsoft.com/openspecs/exchange_server_protocols/ms-patch/).
Opening a file reads its header, lookup table and the directory tree of each image,
and checks each tree against its SHA-1. File content is decoded chunk by chunk when a
member is read, and must match its SHA-1. `Verify` reports that check
as `ArchiveIntegrityChecks.Digest`.

A WIM with one image lists its paths as they are. With more than one image, every path
starts with the image number and each image has a directory record of its own (`1/`,
`2/`), in file order. Image names and the other XML data are not reported.

| Item | Presentation |
| --- | --- |
| Times | Creation, last access and last write time |
| Hard links | The first name in an image is the file; later names are `HardLink` members that point to it |
| Symbolic links and junctions | `SymbolicLink` members with `LinkKind` and the target as stored; never followed |
| Other reparse points | `Special` members without content. Files inside such a folder are listed and read as usual |
| Named streams | `file:stream` members with `IsAssociatedFile`, readable by ordinal and left out of extraction |
| Unix mode | Reported when the writer stored one, as 7-Zip does |

XPRESS chunks can be 4, 8, 16, 32 or 64 KiB; LZX chunks are 32 KiB. `MaxWindowBytes`
bounds the chunk size. A split set opens
from all its parts in order, as paths or streams; one part on its own is refused.
LZMS compression, solid resources, resources that span parts and files encrypted by
Windows (EFS) are unsupported. Security descriptors, short names, file attributes and
the optional integrity table are not reported or checked.

The fixture manifest records the members of an image written by 7-Zip. Compressed
images in the tests come from a generator that follows the same documents.

## 7z reading

The reader applies the same portable-path checks to every file-table record
before selection. It checks the start header and next header CRCs. Reading
any member of a solid folder decodes that whole folder once and checks its
declared packed, folder and member CRCs, including unselected siblings.
Selected links and special files are refused. Listing decodes encoded
metadata and leaves file payloads alone.

Sizes, entry counts and expansion obey the reader or extraction limits.
Folders are decoded through a sliding history, so their size is bounded by
those limits and not by memory. A folder needing more than 256 MiB of LZMA
history also requires `MaxWindowBytes` to cover it, and combined encoded-header
metadata is capped at 64 MiB. The retained portable-path index also observes MaxMetadataBytes. Work accounting includes compressed input, decoded output and
LZMA and LZMA2 probability-table initialization and resets. A folder can apply Delta
after Copy, LZMA, LZMA2, PPMd or Zstandard. A data folder can instead apply x86, PowerPC, IA-64, ARM, ARM Thumb, SPARC, ARM64 or RISC-V.
A branch filter can also consume packed or decrypted bytes directly, without a compression coder.
Only ARM64 and RISC-V accept a four-byte start property in 7z, aligned to four and two bytes respectively.
The filter runs across the entire folder, including its unselected members. Member and folder CRCs apply to the reconstructed bytes.
Deflate and Deflate64 data folders require one complete raw stream. Their history is capped at
32 KiB and 64 KiB respectively and also observes `MaxWindowBytes`.
Zstandard data folders (method `04F71101`, as libarchive and 7-Zip builds with Zstandard write them) take one or more frames.
Their windows are bounded by `MaxWindowBytes`.
BCJ2 follows the folder's packed input indices and bind pairs. It requires exact
consumption of all four inputs and a zero terminal range code. LZMA and LZMA2
inputs observe MaxWindowBytes and spill to private temporary files above 8 MiB.
Intermediate I/O and reconstruction count toward decompression work. The
expanded byte count covers the final folder once.
With `Stored` (Copy), the writer emits plain headers and one stream per nonempty file unless told otherwise.
With LZMA and LZMA2 it emits solid folders of up to `SolidBlockSize` bytes (16 MiB) and an
LZMA-encoded header, except when the header is at most 100 bytes. `Solid` and `CompressHeader`
override both. A file is never split between folders.
The optional `BranchFilter` applies any of the eight simple transforms before compression, starting at zero per folder.
LZMA2 is the default compression method. Every member has its own checksum. Empty files
and directories occupy only metadata. Solid LZMA2 emits one complete stream.
The LZMA2 encoder can match across chunks and across member boundaries in a solid folder.
Extraction preserves authored modification times and unfiltered empty directories.
Unix modes can be restored on Linux and macOS.

The [7-Zip producer fixtures](../OfficeIMO.Archives.Tests/Fixtures/IndependentSevenZip/manifest.json)
cover plain and encoded headers, solid LZMA and LZMA2, Delta and Copy.
The [branch-filter fixture replay](../../Build/Archives/SevenZipBranchFilters/README.md) compares
x86, ARM and ARM64 bytes and covers instructions crossing member and compression chunk boundaries.
[SolidCopyMatchesProducerBytesAcrossAMemberSplit](../OfficeIMO.Archives.Tests/SevenZipBranchFilterTests.cs)
compares all eight simple filters against 7-Zip output across a member boundary.
The [split and prepended archive replay](../../Build/Archives/SevenZipEnvelope/README.md)
covers seams in the signature, input offsets, packed data and encoded metadata.
The [Deflate fixture replay](../../Build/Archives/SevenZipDeflate/README.md) covers solid substream boundaries,
exact packed and decoded lengths, and the Deflate64 length and distance extensions.
The [Zstandard fixtures](../OfficeIMO.Archives.Tests/Fixtures/IndependentSevenZipZstandard/README.md) come from libarchive.
The [BCJ2 wire specification and replay](../../Build/Archives/SevenZipBcj2/README.md)
cover the four input lanes, terminal checks and verified native folder layouts.
Set `OFFICEIMO_7Z_TOOL` to an independent 7-Zip executable to run the opt-in writer check.
The [7z format description](https://github.com/ip7z/7zip/blob/main/DOC/7zFormat.txt)
and [XZ format description](https://tukaani.org/xz/xz-file-format.txt) document the container and LZMA2 dictionary properties.

### ZIP XZ reading and writing

Method 95 reads a single complete XZ stream with no trailing stream or padding.
Verification checks XZ block checks when present, the Index and Footer, the ZIP
CRC-32 and the exact declared plaintext length. The shared XZ filter and
dictionary limits apply. The writer emits one CRC-32 checked XZ stream for a
nonempty entry and uses Store for empty entries. Read and write support the
classic and ZIP64 envelopes and data descriptors. The
[independent fixtures](../../Build/Archives/ZipXz/README.md) cover native classic
production and authored ZIP64 framing at small actual sizes.

### PPMd in ZIP, 7z and legacy RAR

ZIP method 98 uses PPMd variant I revision 1 with orders 2 to 16 and 1 to 256 MiB of
model memory. The model can restart or be cut back when its memory is full. The third
documented choice, freezing the model, raises `NotSupportedException`. The stream
must finish cleanly at the declared length, with or without the end mark that 7-Zip writes. The declared
model memory must fit within `MaxWindowBytes` (64 MiB by default).

7z folders use variant H with orders 2 to 64 and at least 2 KiB of model memory. A
folder that declares more than 256 MiB also requires `MaxWindowBytes` to cover it.
The stream has no end mark, so a wrong length is caught by the folder and member CRCs.

Legacy RAR uses variant H as well, with its own block headers and escape codes. See
[Legacy RAR reading](#legacy-rar-reading).

The declared size caps the model. Its memory is allocated as the model grows, and each
step briefly holds the old and the new copy. Growing and cutting back the model count towards `MaxDecompressionWorkBytes`. PPMd is read-only.
The [fixtures](../OfficeIMO.Archives.Tests/Fixtures/IndependentPpmd/manifest.json) come
from 7-Zip through a [generator script](../../Build/Archives/New-PpmdFixtures.py).

### 7z AES reading

The [AES wire specification and independent fixtures](../../Build/Archives/SevenZipAes/FIXTURES.md)
cover native encrypted headers, solid files, SHA-256 derivation and ambiguous checksum failures.

Set `Password` on reader or extraction options.
An empty string supplies an empty password. A clear header exposes inventory
without a credential. An encrypted header needs the password before names
are available. A single password is used throughout an operation.

Data folders support 7z AES-256-CBC alone or followed by Copy, LZMA, LZMA2,
PPMd, Zstandard or BZip2. AES, then Copy, LZMA, LZMA2, PPMd or Zstandard, then one simple branch filter
is also supported in that coder order. Encrypted headers support AES alone or followed by LZMA. Selected
solid folders verify every declared CRC, including those of unselected
members. Encrypted data requires decoded CRC coverage for all nonempty
members. An encrypted header requires full decoded CRC coverage. The CRCs
check decoded bytes. The format has no authentication tag.

The encrypted packed extent must match its declared logical length padded
to a complete AES block. Decrypted data passes to the decoder in bounded
chunks. Ordinary key derivation accepts powers up to 20, with up to 2^22
rounds, 128 MiB of key-derivation input and 64 derivations per archive open.
Folders with the same power and salt reuse the key during that open and
start decryption with their individual IVs. Power 63 uses the format's direct
key spelling. Passwords are limited to 1,024 UTF-16 code units. Key work counts towards
`MaxDecompressionWorkBytes`.

The [independent AES fixtures](../OfficeIMO.Archives.Tests/Fixtures/IndependentSevenZipAes/README.md)
cover stored and compressed payloads, solid folders, encrypted headers,
salt and IV spellings, empty passwords and ciphertext boundaries.

### 7z AES writing

Set `SevenZipArchiveWriterOptions.Password` to encrypt every data folder,
independent or solid, with 7z AES-256-CBC as the first coder, followed by
Copy, LZMA or LZMA2. The key is derived once per archive from the password's
UTF-16LE code units with power 19 (2^19 SHA-256 rounds) and no salt, the
spelling 7-Zip writes. Each folder starts from its own random 16-byte IV, so
encrypted archives differ on every run. The last block is zero-filled. Every
nonempty member keeps its decoded CRC-32, which readers need to detect a
wrong password. An empty string is a valid password.

Names, sizes and times stay readable unless `EncryptHeader` is also set,
matching 7-Zip's default. `EncryptHeader` stores the header as an encoded
header encrypted with AES alone or, with `CompressHeader`, AES followed by
LZMA, and requires `Password`. Passwords are limited to 124 UTF-16 code units,
the longest whose power-19 key derivation stays within the reader's 128 MiB
key-derivation limit. 7-Zip 26.06 tests and extracts these archives.

### Split volumes and prepended 7z archives

Pass a single `.7z.001` path, or the `.001` path of any other sliced archive, on its own or in the volume list to `ArchiveReader.Open` or
`ArchiveReader.Extract` to open the whole numbered sequence. Discovery uses regular sibling files and stops at the first missing
consecutive suffix. The numeric range is `.001` through `.999`. Path discovery
uses the platform's physical file identity support.
Explicit volume stream methods consume parts in caller order from
their current positions and leave the streams open. Empty parts contribute
zero bytes. The entire input sequence counts toward `MaxInputBytes`.

Set `MaxPrefixBytes` on reader or extraction options to
search for a 7z signature after prepended bytes. The default is zero and
the maximum inclusive start offset is 8 MiB. The first candidate with a
valid Start Header CRC supplies the relative coordinate origin. Its Next
Header and payload still pass the ordinary 7z checks. Generic detection keeps
a recognized leading format, reads a file that ends with a ZIP end record as
ZIP, and gives a CRC-valid 7z candidate precedence over scanned RAR magic. The prepended bytes are
read as data. Recovery of damaged or zero-placeholder headers is unsupported.

## Parallel encoding

`PartSize` on `ArchiveCompressionOptions` and `ArchiveWriterOptions` splits xz and Zstandard output into parts of 64 KiB
to 1 GiB, encoded independently on up to `MaxDegreeOfParallelism` threads and written in input order. It applies to
`ArchiveCodec`, .tar.xz, .tar.zst and ZIP members compressed with xz or Zstandard.

- Part boundaries are fixed by `PartSize`, so the bytes don't depend on the thread count, the write sizes or the machine.
  Without `PartSize`, output is unchanged and encoding stays on the calling thread.
- xz: one Block per part, with Compressed Size and Uncompressed Size in the Block Header. The LZMA2 dictionary is the
  level's, or for a smaller part the smallest power of two from 4 KiB that holds it. `xz -T` decodes such streams in parallel.
- Zstandard: one frame. Each part starts with no history, no repeated entropy tables and no repeat offsets, and an
  empty raw block ends the frame. The window is no larger than the part.
- Memory: up to `MaxDegreeOfParallelism` parts are encoded at once, and one more part is filled while they run. Each
  part has its input buffer, encoded output and encoder, and they stay allocated until the writer is disposed.
- Zstandard with `ZstandardSeekTable` (requires `PartSize`): one frame per part, each declaring its content size and
  carrying a content checksum, followed by a seek table in a skippable frame with the checksum flag set. An empty input
  is one empty frame.
- 7z LZMA2 folders and the other codecs don't use parts.

## Seekable Zstandard

The [Zstandard seekable format](https://github.com/facebook/zstd/blob/dev/contrib/seekable_format/zstd_seekable_compression_format.md)
version 0.1.0 is written by `ArchiveCompressionOptions.ZstandardSeekTable` and read by `ArchiveReader`.

- `ArchiveReader.OpenRead` on a single Zstandard file whose stream ends with a seek table returns a seekable stream that
  skips the frames before the requested position, decodes the whole frame holding it and keeps the most recent one.
  Each frame must decode to the size its entry lists, pass its content checksum when the frame has one and, when the
  table has checksums, match the entry's checksum; a frame with neither checksum is checked by size only. Otherwise the read raises `OfficeInvalidFileException` with the input offset of the frame, or of its content checksum when that checksum doesn't match. A frame
  whose window exceeds `MaxWindowBytes` raises a limit error. The file's length counts against `MaxExpandedBytes`
  when it is opened and against `MaxEntryBytes` when it is read. Synchronous reads from `CopyTo` and `Verify`, and asynchronous reads, stop a
  frame decode when cancelled. Frames listed as empty are decoded
  and checked by the read that reaches the end of the content, so a complete read, `CopyTo` and `Verify` check every
  frame; frames a partial read never reaches aren't verified.
- Decode work is charged as frames are decoded, including when a frame is decoded again after a seek, and every stream
  opened on the file shares the reader's `MaxDecompressionWorkBytes`, claiming it charge by charge so streams read at
  the same time can't together exceed it, and counts in `DecompressionWorkBytes`, which
  keeps counting after the reader is disposed. Nothing is reserved up front for the whole file, so every frame decode
  also counts its decoded bytes against the operation's `MaxExpandedBytes` and `MaxCompressionRatio`. Opening the file
  decodes frames until it has the first 512 bytes, to tell a TAR from a single file, so damage in a nonempty frame among
  them fails the open; an empty frame among them is checked only when a read reaches the end. Their work and decoded
  bytes count as well when the stream is then decoded whole.
- The table is used only when its skippable frame size matches the footer, the reserved descriptor bits are zero, every
  entry has a nonzero compressed size, the compressed sizes add up exactly to the table's offset, every frame
  decompresses to at most `MaxWindowBytes` and fits in one array (just under 2 GiB) and there are at most 1,048,576
  frames. Any other stream, a TAR inside
  it and an empty-TAR-looking first block are decoded whole, as for any Zstandard input.
- `ArchiveCodec.Decompress` and extraction decode the whole stream and pass over the table as a skippable frame.
- Reference: the fixtures from the reference `seekable_compression` example (zstd 1.5.7) at 4 KiB, 64 KiB and
  100,000-byte frames are read through the table, and the reference `seekable_decompression` example reads ranges of
  OfficeIMO output in an opt-in test.

## Writing volumes

`ArchiveWriterOptions.VolumeSize` splits the output of `ArchiveWriter.Create(path, ...)` into volumes of at most that
many bytes, from 64 KiB up; stream writers refuse it. The archive is staged as usual and cut when it is finished, so a
failed or abandoned writer leaves no volume behind, and every volume name must be free.

- ZIP is written as a split archive: the split marker, then members whose local headers, data descriptors, central
  headers and end records each stay within one volume, while member data may cross volumes. Central headers carry
  their disk number and an offset relative to that disk, and the end records carry the disk counts. Volumes are named
  `name.z01`, `name.z02` and so on, with the destination as the last volume. A split ZIP that fits one volume is an
  ordinary `.zip` with the single-segment marker. At most 999 volumes are written. Copying members without
  recompression, as `ArchiveEditor` does for ZIP, is not combined with volumes. 7-Zip 26 reads the volumes directly.
- Every other format is cut into byte slices, `name.001`, `name.002` and so on, each `VolumeSize` long except the last.
  `ArchiveReader` and 7-Zip join them back.

## Unix modes and links

`unixMode` on `ArchiveWriteEntry.File` and `Directory` takes the twelve permission bits (setuid, setgid, sticky and
read, write and execute for owner, group and others). Files default to `0644` and folders to `0755`. With
`preserveUnixPermissions`, `FromDirectory` reads each item's mode on Linux and macOS.

| Format | Modes | Symbolic links | Hard links |
| --- | --- | --- | --- |
| TAR | Header mode | Type `2`; targets over 100 bytes or not ASCII add a pax `linkpath` record | Type `1`, naming a file added earlier |
| ZIP | External attributes with a Unix host | Stored member whose content is the target, type `0xA000` | Refused |
| 7z | Attribute high word with the Unix extension flag | Member whose content is the target | Refused |
| cpio | Header mode | Mode `0xA000` with the target as data | Refused |
| ISO 9660 | Rock Ridge `PX` | Rock Ridge `SL`, with `.`, `..` and root components; requires Rock Ridge | Refused |
| ar | Header mode | Refused | Refused |
| CAB | Refused | Refused | Refused |

A refused entry fails `Add` without writing any of its own bytes. A path writer then publishes nothing; a ZIP writer on a caller's stream has no rollback, so entries added before the refusal stay in that stream.

Extraction refuses selected links by default; links that `IncludeFile` leaves out are not refused. `ArchiveExtractionLink.Skip` leaves links out;
`ArchiveExtractionLink.Create` validates every link once the files are staged and creates them after publication.
Symbolic link targets must be relative, may not name a drive, and must resolve inside the destination, walking each
step from the link's folder without passing through another link. Targets are held to `MaxPathLength` and
`MaxPathDepth`. A hard link must name an extracted file by its exact path. A new destination
receives its links in staging, before it is published. In a merge, every link is checked against the destination's
existing links and folders before any file moves, a hard link may not name a file the merge keeps, and an existing entry at a
link's path is replaced only under `Overwrite`, because links carry no time for `OverwriteIfNewer`. Links are
read from TAR, ZIP (Unix-authored members of type `0xA000`), 7z, RAR5, legacy RAR, RPM, XAR, macOS installer packages, cpio, ISO 9660, UDF and WIM. Symbolic links use
the platform's link call; on Windows they need Developer Mode or the privilege to create them.
`ArchiveExtractionPermission.Execute` restores execute bits and `All` restores the nine read, write and execute
bits of files; setuid, setgid and sticky bits are never applied, and folders keep the platform's default.

## Legacy RAR reading

- Use `ArchiveReader.Open` with a path or stream for one complete archive and with a list of
  paths or streams for ordered volume sets. Stream-set APIs
  snapshot each stream from its current position and leave caller streams open. A volume
  set uses one private snapshot that spills after 8 MiB of aggregate input.
- The volume overload of `ArchiveReader.Extract` accepts ordered streams or explicitly supplied paths. Path
  sets begin at `.part1.rar` (or `.part1.exe`) with a consistent digit width, or at `.rar` followed by
  `.r00`, `.r01` and later suffixes through `.r99`. Old-style paths preserve the
  complete shared stem, including any `.part1` suffix. The reader uses declared
  split and successor fields and accepts exact EOF in the qualified older end-less sets.
  Continuation parts share one entry charge for their logical member. Volume count
  and compressed input have separate limits.
- Inventory checks headers and preserves names and compression tags. Reads verify
  stored lengths, intermediate packed checksums and the complete logical member CRC-32.
  Represented footer indices are checked during inventory and optional volume CRCs are
  checked before verified data is exposed. Extraction uses portable paths and private staging.
  The header check validates the extent of optional extended-time fields.
  On Linux and macOS, `UnixPermissions` applies the permission bits of regular files
  authored by a Unix host.
- The version-29 LZ profile (methods `0x31` through `0x35`) reads members with any dictionary
  from 64 KiB to 4 MiB, the range RAR 4 writes. The window grows with the decoded data
  and stays within `MaxWindowBytes`; a declared dictionary or size allocates nothing by itself.
  Stored members, directories, links and unsupported
  members can share the archive. Every compressed member starts with fresh
  state. The decoder reads overlapping matches, recent distances and fresh
  or retained Huffman tables within a member. Inventory probes each bounded
  first table. Selected reads verify terminal framing, final padding, packed
  EOF, decoded length and CRC-32. Table and payload work count toward the
  operation budget. The tables of the first 4,096 members are kept and count toward `MaxMetadataBytes`. Those of
  later members are read again with the content. RAR applies
  filters to many executables, bitmaps, audio files and tables. The E8, E8/E9, delta, RGB and audio
  filters that RAR 6.24 writes are reversed, and the CRC-32 is checked on the result. Their buffers count
  toward `MaxWindowBytes` together with the history, and their work toward `MaxDecompressionWorkBytes`.
  Ranges that overlap, are out of order or use parameters RAR never writes are rejected as invalid.
  Filter programs are recognised by size and CRC-32 and never run. A member with an unknown program or
  the Itanium filter fails on its own with `NotSupportedException` that names the filter, and later
  members of its solid group still read. The checksum of such a member can't be checked when a later one depends on it.
  An extraction that selects an unsupported member fails before it publishes anything; leave it out with `Include`. See the
  [filter notes](../../Build/Archives/RarLegacy/RAR4-FILTERS.md), the
  [general LZ evidence](../../Build/Archives/RarLegacy/GeneralLz/V29-GENERAL-LZ-WIRE.md)
  and the [multi-member evidence](../../Build/Archives/RarLegacy/MultiNonsolid/V29-MULTI-NONSOLID-WIRE.md).
- PPMd blocks, which RAR uses for text, are read too, also next to LZ blocks in the same member and
  with filter commands inside them. A model carries on through blocks and the members of a solid group, across volumes. Models have
  orders 2 to 64 and 1 to 256 MiB of memory, which must fit within `MaxWindowBytes` (64 MiB by default)
  and is allocated as the model grows. See the [PPMd block notes](../../Build/Archives/RarLegacy/RAR4-PPMD.md).
- Solid archives read groups of those version-29 members. The first member's dictionary
  sets the window of its group. Reads verify the CRC of each required predecessor and count shared
  prefix work once per selection. `PlanRead` accounts for decoded predecessors
  alongside selected bytes. Directories, links and stored
  members between the members of a group don't enter its history and remain independently readable. See the
  [solid state and independent replay](../../Build/Archives/RarLegacy/Solid/README.md).
- Qualified version-29 compressed volumes accept explicitly ordered old and
  new naming schemes for both independent members and solid groups. The
  decoder reads each member's packed bytes across
  physical boundaries, checks the intermediate part CRCs and the represented
  volume CRCs, and verifies the complete decoded member CRC before publication.
  A solid continuation uses the state of its verified predecessors, including
  members that cross volumes. A set can mix compressed, stored and empty files, folders and
  links, encrypted or not. A volume can end between two members, and zero
  bytes may follow its end record unless it is the last one. Each volume needs an end record. See the
  [compressed-volume wire specification and replay](../../Build/Archives/RarLegacy/CompressedSplit/README.md)
  and the [solid-volume evidence](../../Build/Archives/RarLegacy/CompressedSplit/Combined/README.md).
- Names are read from the compact Unicode form or from UTF-8. The compact form can
  lose the high bits of characters outside the basic plane, such as emoji. When the byte
  name next to it holds the complete name, the reader uses that. A name without the Unicode
  flag is read as ASCII or UTF-8. For other bytes set `ZipLegacyCodePage`; without it, opening
  fails with `NotSupportedException`. Path checks run on the decoded name.
- `Password` opens members and headers encrypted with AES-128 (unpack versions 29 and 36):
  stored, compressed, solid and split members. Older ciphers return the `RAR_LEGACY_ENCRYPTION`
  diagnostic. Each salt needs 2^18 SHA-1 rounds, which count towards
  `MaxDecompressionWorkBytes`. The reader keeps up to 64 derived keys and clears them when it is
  disposed. RAR uses only the first 127 UTF-16 code units of a password.
- The format stores no password check. A wrong password is only noticed when a header or
  member fails its checksum, so `OfficePasswordException` with the reason `Incorrect` can also
  mean damaged data. With PPMd, a wrong password can also look like a member that needs more
  memory, which raises `OfficeLimitExceededException` for `MaxWindowBytes`. No content is
  returned before the member's CRC-32 matches.
- Windows up to 4 MiB were checked with constructed archives that use the first and last distance of
  each step, and mixed volume sets with sets made by RAR 6.24.
- Compressed, solid and split encrypted members, encrypted headers and a 60-character password
  were checked with archives made by RAR 6.24. Stored members of version 36 and members without
  a salt were checked with constructed archives that 7-Zip 26.06 also reads.
- RAR 6.24 for macOS keeps only the low 16 bits of password characters outside the basic plane.
  An archive it made with `😀` in the password opens when `\uF600` replaces that character.
  The reader doesn't try this by itself.
- `ArchiveReader.Comment` returns the archive comment when it is marked as UTF-16 or is plain
  ASCII. It is null for a comment in another 8-bit encoding, because the archive doesn't say
  which one, and for a damaged comment. Recovery records, other service records and
  the older comment, authenticity and recovery blocks are skipped by their declared sizes.
- Symbolic links from Unix hosts are listed with their target and follow
  `ArchiveExtractionOptions.Links`. A link inside a solid group is listed without its target.
- The marker is searched in the first 1 MiB and must be followed by a valid main header. In a
  volume set the first volume can be the self-extracting file, named `.exe` or `.sfx`, when it is a path or a
  seekable stream. Other data after
  the end record is accepted only behind such a module.
- Unsupported compressed profiles return the `RAR_LEGACY_COMPRESSION` inspection diagnostic.
  The [independent fixture provenance](../OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/README.md)
  records producer files and separately checked checksum cases.
  The [wire specification and replay](../../Build/Archives/RarLegacy/README.md) document both volume layouts,
  and the [format notes](../../Build/Archives/RarLegacy/RAR4-SUPPLEMENT.md) names, encryption, comments and links.

## RAR5 reading

- Signature discovery considers the first 1 MiB before an archive and leaves
  the preceding bytes inert. Each primary header has a CRC-32, a body of at
  most 2 MiB, and byte-offset diagnostics. The locator and Quick Open cache
  never select file paths or payload offsets.
- Copy and filesystem extraction transfer stored and supported compressed
  payloads in bounded chunks. `MaxWindowBytes` (64 MiB by default)
  bounds the dictionary of each member that is read. DELTA, x86 E8,
  x86 E8/E9 and ARM filters apply before checksum verification and publication.
  The reader requires exact packed and unpacked boundaries and verifies
  each declared checksum. Nonempty stored members require an integrity check.
  Complete in-memory reads return caller-owned payloads.
- A selected solid continuation decodes and verifies its required compressed
  predecessors from the group's starter. Predecessors count toward decompression
  and expansion limits. Grouped reads process each required prefix once and
  return only selected entries. The starter fixes the dictionary capacity.
  Continuations can declare smaller dictionaries. Dependencies across a clear-bit
  stored file or an unsupported compressed record are outside this profile.
- Supply volumes explicitly in order. At most 256 volumes share the input,
  entry, metadata, expansion and work limits. Split files verify declared
  packed-part checks on earlier volumes and the final check on the whole
  unpacked member. Solid state can carry across volumes.
- Listing reports directories, stored and compressed members, comment availability,
  redirection targets, owner fields and file times. Subsecond Unix times retain
  all nine digits. A file copy reads the verified bytes of an earlier regular
  member. File copies targeting solid continuations are outside this profile.
  Filesystem links and ownership remain metadata, and extraction
  never creates junctions or follows redirection targets on disk.
- Inspection verifies stored UTF-8 comments. Compressed comments and
  compression profiles outside the supported member contract raise
  `Rar5CompressionNotSupportedException` when accessed.
- `Password` enables AES-256 for known-size regular files. Standalone
  non-solid archives can store files or use version-0 method 3. Standalone
  solid archives and explicitly ordered split archives use the qualified
  version-0 method-3 profile. Public and encrypted headers are supported for
  the standalone and split cases, including solid volume sets with
  CRC-32 or BLAKE2sp and no service records. Each encrypted member requires
  a password verifier and exactly one supported CRC-32 or
  BLAKE2sp field. The reader accounts for key derivation in the cumulative work
  limit and caps the KDF exponent at 16.
- Public headers expose member metadata without a password. Encrypted headers
  require a password before opening the inventory. Verification distinguishes a
  missing password, a rejected password, and corruption detected after the
  password check. Verified output still requires exact decoded size,
  ciphertext alignment, and the declared integrity check.
- A split encrypted member uses one AES stream across all of its ordered
  physical parts. Later parts can begin within a cipher block. Intermediate
  checks verify the owning part's ciphertext. The terminal check verifies the
  complete decoded member. The member's integrity mode is taken from its
  terminal record. A selected solid continuation also reads and verifies the
  required predecessors.
- Encrypted-header solid split sets with version-0 method-3 BLAKE2sp members
  support the verified stored UTF-8 archive comment and an optional Quick Open
  record. `ArchiveReader.Open(volumes).Comment` returns the verified
  comment. The reader checks the Quick Open locator against the sequentially
  found record, skips the cache body and reads members from primary headers.
  A nonfinal volume with a verified Quick Open end may have the exact observed
  18-byte zero trailer. See the [service and end-marker evidence](../../Build/Archives/Rar5Encryption/RAR5-AES-SERVICE-END-WIRE.md).
- Encrypted SFX, other encrypted service layouts, encrypted stored splits and
  additional trailing-byte and codec profiles remain unqualified. See the [standalone
  AES brief](../../Build/Archives/Rar5Encryption/RAR5-AES-WIRE.md), [solid
  brief](../../Build/Archives/Rar5Encryption/RAR5-AES-SOLID-WIRE.md) and [split
  brief](../../Build/Archives/Rar5Encryption/RAR5-AES-SPLIT-WIRE.md).

See the [compressed wire specification](../../Docs/officeimo.rar5-wire-specification.md)
for block framing, history, filters and completion rules, and the
[solid and split specification](../../Docs/officeimo.rar5-solid-split-specification.md)
for group and volume boundaries.

The [RARLAB technical note](https://www.rarlab.com/technote.htm) defines the
container, the [BLAKE2 paper](https://www.blake2.net/blake2.pdf) defines the
parallel tree, and [RFC 7693](https://www.rfc-editor.org/rfc/rfc7693) defines
the BLAKE2s node hash. Fixture commands and checksums are recorded beside the
[RARLAB fixtures](../OfficeIMO.Archives.Tests/Fixtures/IndependentRar5/rar5-provenance.json).
