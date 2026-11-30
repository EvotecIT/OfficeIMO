# Archive codecs and containers design

`OfficeIMO.Archives` reads ZIP, 7z, CAB, MSI, TAR and gzip, writes deterministic ZIP, MSZIP CAB, TAR and gzip, and owns extraction safety, budgets, read plans and verified copies. This page sets the target codec and container set beyond that, where each piece lives, the order it lands in and how it is proved. Open work lives in the [roadmap](ROADMAP.md#archive-containers); delivered behaviour moves to the [archive support matrix](../OfficeIMO.Archives/SUPPORT.md).

## Goals

1. **Every codec in managed code.** No native libraries, P/Invoke or new runtime dependencies. Codecs are written from their primary specifications; no code is copied, ported or adapted from other projects.
2. **Hostile input is the normal case.** Limits on input, output, expansion, entries, metadata, dictionary/window size and decode work are on by default and reported through the existing `OfficeInspectionResourceLimitException`. Decoder memory is admitted from the declared window or dictionary before allocation. Malformed input fails with a typed error that names the format, the byte offset and what was expected; no truncated result is returned.
3. **Deterministic output.** Every encoder writes the same bytes for the same input and options on every platform, target framework, CPU and thread count, as the ZIP, TAR and gzip writers already do. SHA-256 pins of reference outputs guard it. Encrypted output is the exception: each encrypted entry gets a fresh random salt (WinZip AES requires a different salt per file, and a reused salt shows whether two encrypted files are identical), so pins cover unencrypted output and encrypted entries are checked by decrypting them.
4. **One API shape.** One-shot `Compress`/`Decompress` methods, a span-based encoder/decoder that reports `OperationStatus`, and a `Stream` wrapper, each taking an options object. Containers keep the existing `ArchiveInspector` / `ArchiveReader` / `ArchiveExtractor` / writer surfaces rather than gaining a parallel facade.
5. **Portable.** `netstandard2.0`, `net472` and current .NET; NativeAOT, trimming and browser WebAssembly. A codec nobody calls is trimmed away: no static registry roots every codec.

## Current contracts

The [archive support matrix](../OfficeIMO.Archives/SUPPORT.md) records the
supported profiles and limits. Formats share passive inventory by source
ordinal, grouped read planning, verification results, private staging and
portable extraction paths. CAB/MSI and 7z verify complete selected folders.
Stored RAR5 verifies split-piece and complete-member checksums while streaming.
Complete in-memory reads retain their documented array limits.

ZIP and gzip use a managed Deflate decoder with 32 KiB of history. CAB and other
Core consumers retain their own qualified paths. The 7z reader supports
Copy, LZMA and LZMA2 with an optional final Delta filter. Managed writers cover
ZIP, CAB, ar, cpio, TAR, gzip, Zstandard, LZ4 and the Copy profile of 7z.

New readers enter through signature detection, passive inventory, planning,
verified member reads and staged extraction. The Reader adapter uses the engine
and passes through the caller's operation budget. Codecs without a signature,
such as Brotli, need an explicit format or a source name.

## Package placement

No new packages. Codecs live in `OfficeIMO.Archives` and `OfficeIMO.Core`:

- A codec starts as internal types in `OfficeIMO.Archives`. Single-stream facades such as `ZstandardArchive` sit next to `GZipArchive` in the `OfficeIMO.Archives` namespace. Lower-level public codec types (span encoders and decoders, checksums) go in `OfficeIMO.Archives.Compression`.
- A codec moves into `OfficeIMO.Core` (internal, like LZX and Deflate validation today) when a second package needs it. Brotli goes straight to Core: WOFF2 font decoding in Core and Brotli CSV files only work on .NET 8 and later today, because they use the runtime `BrotliStream`. LZ4 and Zstandard would follow if Arrow IPC buffer compression is added.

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
| TAR, sparse | POSIX pax/ustar, GNU tar manual (sparse formats 0.0, 0.1, 1.0) | Written specification |
| cpio | POSIX odc, SVR4 newc/crc descriptions | Written specification |
| ar | System V/GNU and BSD `ar` format descriptions | Written specification |
| 7z, AES | `7zFormat.txt` | Container written; AES key derivation not specified |
| bzip2 | No formal specification; informal format descriptions only | Decision |
| Deflate64 | APPNOTE names method 9 without defining it | Decision |
| PPMd H and I | Only the reference source | Decision |
| BCJ/branch filters (x86, ARM, ARM64, PowerPC, SPARC, IA-64, RISC-V) | Named in xz and 7z formats, defined only by source | Decision |
| Quantum (CAB) | No Microsoft specification; only independent descriptions of the format | Planned; which description counts as the source is part of the open specification decision |
| CAB creation | [MS-CAB] for the container and MSZIP; for LZX, the LZX data compression format document from Microsoft's Cabinet SDK ([MS-PATCH] LZX DELTA is a derivative, not the CAB format itself) | MSZIP: written specification. LZX: confirm that document as the source before the encoder starts |
| RAR5 container | RARLAB technical note | Written container specification. Compressed payloads need a separate specification. |

## Decisions needed

Package placement is settled above. Open: which sources are acceptable for formats defined only by another project's source code or by informal descriptions.

1. **bzip2:** implement from informal format descriptions and validate only against the reference tool's output, or leave out.
2. **Deflate64:** same question; the only definition is behavioural (64 KiB window, extended length and distance codes).
3. **PPMd:** no specification exists apart from source code. Leave out unless a written description is accepted.
4. **Branch filters and 7z AES key derivation:** defined only by source code. Leave out, or accept independent descriptions.
5. **CAB Quantum:** no Microsoft specification; independent descriptions exist.

These stay out until the decision is made.

## Compressed RAR5

The [RARLAB technical note](https://www.rarlab.com/technote.htm) defines the
container. The [RAR7 decoder notes](https://www.rarlab.com/unrar7notes.htm)
describe changes relative to the earlier decoder. The baseline compressed
bitstream grammar remains unspecified in those publications.

The first read profile would cover unencrypted, non-solid, single-volume
RAR5 algorithm version 0. It needs a reviewed bitstream specification and
independent producer vectors for block framing, table encodings, history
transitions, filters and completion. The [original libarchive author](https://github.com/libarchive/libarchive/pull/1061#issuecomment-419696568)
states that his RAR5 file-block decompressor followed UnRAR structures. The
[rar-rs source notice](https://dfsg-new-queue.debian.org/reviews/rar-rs)
traces its RAR5 analysis to that implementation. These sources do not establish
a specification independent of UnRAR.

An accepted source must document the provenance of the wire rules. Supply the
specification and producer fixtures to the implementation author independently.
Keep the first decoder inside the existing RAR5 path and verify output length
and declared checksums before exposing data. Solid history, compressed volume
sets and algorithm version 1 require separate grouped-read evidence.

## Delivery evidence

The [roadmap](ROADMAP.md#archive-containers) tracks open archive work. New format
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
