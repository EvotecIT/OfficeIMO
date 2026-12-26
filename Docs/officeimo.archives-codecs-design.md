# Archive codecs and containers design

`OfficeIMO.Archives` reads ZIP, 7z, CAB, MSI, TAR and gzip, writes deterministic ZIP, MSZIP and LZX CAB, TAR and gzip, and owns extraction safety, budgets, read plans and verified copies. This page sets the target codec and container set beyond that, where each piece lives, the order it lands in and how it is proved. Open work lives in the [roadmap](Roadmap/archives.md); delivered behaviour moves to the [archive support matrix](../Sources/OfficeIMO.Archives/SUPPORT.md).

## Goals

1. **Every codec in managed code.** No native libraries, P/Invoke or new runtime dependencies. Codecs are written from their primary specifications; no code is copied, ported or adapted from other projects.
2. **Hostile input is the normal case.** Limits on input, output, expansion, entries, metadata, dictionary/window size and decode work are on by default and reported through the existing `OfficeLimitExceededException`. Decoder memory is admitted from the declared window or dictionary before allocation. Malformed input fails with a typed error that names the format, the byte offset and what was expected; no truncated result is returned.
3. **Deterministic output.** Every encoder writes the same bytes for the same input and options on every platform, target framework, CPU and thread count, as the ZIP, TAR and gzip writers already do. SHA-256 pins of reference outputs guard it. Encrypted output is the exception: each encrypted entry gets a fresh random salt (WinZip AES requires a different salt per file, and a reused salt shows whether two encrypted files are identical), so pins cover unencrypted output and encrypted entries are checked by decrypting them.
4. **One API shape.** One-shot `Compress`/`Decompress` methods, a span-based encoder/decoder that reports `OperationStatus`, and a `Stream` wrapper, each taking an options object. Single streams go through `ArchiveCodec` (`Compress`, `Decompress`, `CreateCompressionStream`), and containers through `ArchiveReader` and `ArchiveWriter`, rather than gaining a parallel facade per format.
5. **Portable.** `netstandard2.0`, `net472` and current .NET; NativeAOT, trimming and browser WebAssembly. A codec nobody calls is trimmed away: no static registry roots every codec.

## Current contracts

The [archive support matrix](../Sources/OfficeIMO.Archives/SUPPORT.md) records the
supported profiles and limits. Formats share passive inventory by source
ordinal, grouped read planning, verification results, private staging and
portable extraction paths. CAB/MSI and 7z verify complete selected folders.
RAR5 verifies ordered packed parts and complete logical members. Version-0
compressed reads verify exact block boundaries and any checksums over filtered
output. Solid reads also verify the required predecessors.
Complete in-memory reads retain their documented array limits.

ZIP and gzip use a managed Deflate decoder with 32 KiB of history. CAB and other
Core consumers retain their own qualified paths. The 7z reader supports
Copy, LZMA and LZMA2 with an optional final Delta filter, and BZip2 in simple
data folders. Managed writers cover ZIP, CAB, ar, cpio, TAR, gzip, Zstandard,
xz, lzip, LZ4, bzip2, Brotli, ISO 9660, and 7z with Copy, LZMA or LZMA2.

New readers enter through signature detection, passive inventory, planning,
verified member reads and staged extraction. The Reader adapter uses the engine
and passes through the caller's operation budget. Codecs without a signature,
such as Brotli, need an explicit format or a source name.

## Package placement

No new packages. Codecs live in `OfficeIMO.Archives` and `OfficeIMO.Core`:

- A codec starts as internal types in `OfficeIMO.Archives`. Per-format stream classes such as `ZstandardArchive` and `GZipArchive` are internal; callers reach them through `ArchiveCodec` and select the method with `ArchiveCompression`. Lower-level public codec types (span encoders and decoders, checksums) go in `OfficeIMO.Archives.Compression`.
- A codec moves into `OfficeIMO.Core` (internal, like LZX and Deflate validation today) when a second package needs it. Core owns Brotli for WOFF2 fonts, portable CSV and the Archives codecs. LZ4 and Zstandard would follow if Arrow IPC buffer compression is added.

## Specifications

| Codec or container | Primary source | Status |
| --- | --- | --- |
| Deflate, zlib, gzip | RFC 1951, 1950, 1952 | Written specification |
| Zstandard, dictionaries | RFC 8878 | Written specification |
| Zstandard seekable format | `zstd/contrib/seekable_format/zstd_seekable_compression_format.md` | Written specification |
| LZ4 block and frame | `lz4_Block_format.md`, `lz4_Frame_format.md` | Written specification |
| xxHash32, xxHash64 | `xxhash_spec.md` | Written specification |
| Brotli | RFC 7932 (static dictionary from the RFC appendix, recorded in `Build/third-party-material.json`) | Written specification |
| xz | The .xz file format 1.2.1 | Written; delta filter specified, branch filters only named |
| LZMA, LZMA2 | `lzma-specification.txt`, 7z format notes; xz format for LZMA2 chunks | Already decoded; encoders need only a valid stream |
| lzip | lzip manual, file format section | Written specification |
| CRC-32C, CRC-64 | RFC 3720 (Castagnoli), ECMA-182 | Written specification |
| ZIP, zip64, ZipCrypto | PKWARE APPNOTE 6.3.10 | Written specification |
| WinZip AES | WinZip AE-1/AE-2 specification | Written specification |
| ISO 9660, Joliet, Rock Ridge | ECMA-119, Joliet specification, IEEE P1281 SUSP and P1282 RRIP | Written specification |
| WIM with XPRESS or LZX | Microsoft's *Windows Imaging File Format (WIM)* paper, [MS-XCA] for XPRESS Huffman, [MS-PATCH] for LZX | Written specification; WIM's differences from CAB LZX are confirmed against 7-Zip as a black box. LZMS is not covered. |
| TAR, sparse | POSIX pax/ustar, GNU tar manual (sparse formats 0.0, 0.1, 1.0) | Written specification |
| cpio | POSIX odc, SVR4 newc/crc descriptions | Written specification |
| ar | System V/GNU and BSD `ar` format descriptions | Written specification |
| RPM | [RPM package format 3, 4 and 6, header, tag and large-file references](https://rpm.org/docs/latest/manual/format_v4.html) | Written specification; stripped payload records follow SVR4 cpio where it is silent |
| Debian packages | [deb(5)](https://manpages.debian.org/unstable/dpkg-dev/deb.5.en.html), deb-control(5), deb822(5), deb-md5sums(5), deb-conffiles(5), deb-version(7) | Written specification |
| XAR | [XAR file format](https://github.com/mackyle/xar/wiki/xarformat) | Written description; header numbers for SHA-256 and SHA-512 and hard links confirmed against the macOS xar tool as a black box |
| macOS installer packages | pkgbuild(1), productbuild(1) and pkgutil(1) name the parts; the payload layouts have no published specification | Payload chunks, attribute files, hard links and segmented files described from the output of pkgbuild and productbuild and checked against pkgutil. LZFSE payloads are not covered. |
| 7z, AES | `7zFormat.txt`; [independent AES wire specification](../Build/Archives/SevenZipAes/7Z-AES-WIRE.md) | Qualified AES payload and encrypted-header reader profiles |
| bzip2 | Published format descriptions and reference binaries | [Qualified wire specification](officeimo.bzip2-wire-specification.md) |
| Deflate64 | APPNOTE names method 9; [independent wire evidence](../Build/Archives/SevenZipDeflate/README.md) | Qualified ZIP method 9 and 7z data folders |
| PPMd H and I | Independent description checked against 7-Zip output; [block notes for legacy RAR](../Build/Archives/RarLegacy/RAR4-PPMD.md) | ZIP method 98, 7z data folders and legacy RAR members, read-only |
| BCJ/branch filters | Named in xz and 7z formats; [independent branch-filter evidence](../Build/Archives/SevenZipBranchFilters/README.md) | All eight simple filters qualified for 7z data folders and xz blocks |
| Quantum (CAB) | No Microsoft specification; only independent descriptions of the format | Planned; which description counts as the source is part of the open specification decision |
| CAB creation | [MS-CAB] for the container and MSZIP; for LZX, the LZX data compression format document from Microsoft's Cabinet SDK ([MS-PATCH] LZX DELTA is a derivative, not the CAB format itself) | Written specifications. The CAB LZX writer follows [LZXFMT.DOC](https://am.net/lib/tools/Microsoft/cab-sdk/DOCS/LZXFMT.DOC) for verbatim and uncompressed blocks. |
| RAR5 container | RARLAB technical note | Written container specification. Compressed payloads need a separate specification. |

## Decisions needed

Package placement is settled above. Open: which sources are acceptable for formats defined only by another project's source code or by informal descriptions.

1. **CAB Quantum:** verify the independent descriptions and choose a specification source.

## Compressed RAR5

The [RARLAB format note](https://www.rarlab.com/technote.htm) defines the
container. The [RAR5 wire specification](officeimo.rar5-wire-specification.md)
defines a managed read profile for unencrypted, non-solid, single-volume RAR5
algorithm version 0. It covers methods 1–5 and dictionaries through 64 MiB.
The [interoperability evidence](officeimo.rar5-interoperability.md) ties the
compressed wire rules to reproducible fixtures and expected output.

The [solid and split specification](officeimo.rar5-solid-split-specification.md)
extends that profile to dependent members and explicitly ordered volume sets.
The existing RAR5 reader owns the group history and logical packed stream.
Inspection, verified copying and extraction share the same limits and integrity
checks. Larger dictionaries and algorithm version 1 require separate evidence.

## Delivery evidence

The [roadmap](Roadmap/archives.md) tracks open archive work. New format
profiles use fixtures from independent producers, stable resource limits and
structured corruption diagnostics where the parser can name a byte offset.
Validate written archives with an independent decoder and compare exact bytes
across target frameworks. Compression ratio and throughput are measured on
workloads that perform equivalent verification.

## Benchmarks

`OfficeIMO.Archives.Benchmarks` already runs a OneArchive 1.2.0 lane on `net10.0` for ZIP traversal. Codec comparisons join that project, which stays outside `OfficeIMO.slnx` so comparison packages never enter normal restore:

- One lane per codec and direction (decompress, then compress at matched levels), on a pinned corpus (`silesia.tar` plus small-message and archive workloads), with OneArchive and the runtime codecs where they exist.
- Validation before timing: every lane must decode to the same SHA-256, and compress lanes must round-trip through the reference tool. Lanes doing different work (for example skipping checksum verification) are not compared.
- Compression rows compare size and speed together; a level-for-level comparison is not meaningful across libraries.
- Tests that measure time or memory carry `[Trait("Category", "Performance")]`; CI never runs them. Evidence runs happen on an idle machine and record the machine, runtime and package versions.
