# RAR5 wire evidence and provenance

The fixture matrix contains 34 authored positive archives, seven archives from the official RAR producer, and 16 boundary observations. Both RAR 7.23 and Windows bsdtar 3.8.9 returned the expected bytes from all 41 positive archives. RAR also passed its archive test command for each of those archives. A replay reproduced the reader observations and the SHA-256 of all 99 retained fixture and plaintext files. The checked-in generator produced manifest SHA-256 5d2df66d1dbd8a4c5ceaea92a7591c64b2ed4a294ebdbe42bf65907cdb4e31a5.

## Artifact map

- [RAR5 wire specification](officeimo.rar5-wire-specification.md) defines the initial managed extraction profile, the independently demonstrated wire rules, and strict acceptance decisions.
- The generated `manifest.json` records source script and oracle executable hashes, archive and plaintext hashes, container properties, CLI results, and bit spans. An authored span contains the body-relative bit offset, width, field label, and unsigned wire value. The two largest literal framing cases record a sample of spans.
- [generate_fixtures.py](../Build/Archives/Rar5Fixtures/generate_fixtures.py) produces the archives and invokes the oracles. [wire_vectors.py](../Build/Archives/Rar5Fixtures/wire_vectors.py) defines the synthetic inputs and independently stated byte expectations. [wire_fixture_format.py](../Build/Archives/Rar5Fixtures/wire_fixture_format.py) contains fixture-writing primitives, published container inspection, and first-token inspection for producer archives. The prefix inspector stops before unpacking. It does not decode a member.
- Authored plaintexts of at most 64 KiB also have a sibling expected file. Larger authored plaintexts and all producer plaintexts are specified in the fixture programs and recorded by byte count and SHA-256. That keeps the handoff small and permits regeneration of every expected output.

## Provenance and tools

| Source | Identifying evidence | Role |
| --- | --- | --- |
| [RARLAB public RAR5 format note](https://www.rarlab.com/technote.htm) | Retrieved 2026-11-30, SHA-256 37fe890e2c02c4d3bc6f5e8c617f368175ebbb924e0608c52a99b986cea4dc96 | Outer headers, versions, sizes, method IDs, member CRC-32 and BLAKE2sp. The note does not specify the compressed bitstream. |
| [Bitplane research note](https://github.com/bitplane/rar-research/blob/148a52ae8a9bb08cd8bcbaef8d1be3f84aaf51e8/doc/RAR5_FORMAT_SPECIFICATION.md) | Commit 148a52ae8a9bb08cd8bcbaef8d1be3f84aaf51e8, file SHA-256 dfc0087fda343d3fea16161a8b017cf53d0d23dbdf1a08bc198fa30da426061f | Hypotheses to test. The decoder handoff uses the independently observed evidence for its wire contract. |
| [RARLAB RAR 7.23 Linux x64 release package](https://www.rarlab.com/rar/rarlinux-x64-723.tar.gz) | Package SHA-256 759b4b6aa0d9f77131882162951193f3a0e54bf60e1d8dc4255aa308accab588. Linux RAR binary SHA-256 56c3c4fd46faa7a9f52264d30cb96813e19ec7c4587d9f18424d7e909cf78555. | Normal a, t and p CLI commands under the installed WSL Ubuntu x86_64 instance. The package's command help described producer switches. |
| Windows system bsdtar using libarchive 3.8.9 | SHA-256 a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e. Full version string in the manifest. | Independent direct extraction to stdout using -xOf, invoked through WSL. |

The research document's author describes consulting decoder sources, and a later revision removes citations to UnRAR-derived 7-Zip decoders. The document therefore supplied leads rather than authority for a wire rule. The artifacts here use newly authored fixture programs, synthetic inert inputs, producer archives, and ordinary published CLI behavior. This research did not open third-party decoder source, import external codec code, analyze binary instructions, or run unpacked fixture contents. [Author’s research account](https://bitplane.net/log/2026/05/rars/) · [Provenance correction](https://github.com/bitplane/rar-research/commit/c8a280d28a466e13d05812a2415ab0359950c823) · [7-Zip license](https://www.7-zip.org/license.txt)

The producer binary was used from the official trial distribution during its fresh evaluation period. Its binary and package are separate from the evidence. The published RAR and WinRAR EULA and bundled Linux terms were inspected. The EULA distinguishes normal archive use from reverse engineering the named software or using its code to recreate the proprietary compression algorithm. Evidence here comes from output-only invocation on synthetic data. [RAR and WinRAR EULA](https://www.rarlab.com/license.htm)

## Wire rules and independent evidence

| Wire area | Positive fixtures | What the data establishes |
| --- | --- | --- |
| Algorithm activation | method-1 through method-5, producer-m1 through producer-m5 | The identical authored body works under all five method values with algorithm version 0. The official producer made five distinct packed payloads, each with 34 blocks, from one plaintext. |
| Block framing | frame-size-2, frame-size-3, padding-ones, all producer files | One-, two- and three-octet header sizes, little-endian body sizing, XOR header check, meaningful high bits of the final byte, and octet alignment between frames. The XOR negative control isolates the check byte. The three-octet sample has a body exceeding 65,535 bytes. |
| Table lifetime | reuse-tables, replace-tables, new-tables-preserve-history | A block can choose reuse or full replacement. Replacing the Huffman codes retains the raw history and previous match state. |
| Precode | precode-zero-escape, precode-literal-fifteen, mixed-main-lengths, every producer prefix | Four-bit length entries with both interpretations of 15, canonical ordering by code width and symbol, and checksum-verified data under a length-15 main code. |
| Alphabet payload | long-repeat-level, repeat-length-after-zero-run, offset-huffman-low, repeat-rotation, underfull-main-tree-used-prefixes | Four ordered tables with offsets 0, 306, 370, 386. Combined zero runs and repeated lengths. The manifest contains precode codes 16–19. The repeat-length-after-zero-run row forces 18→16 and 19→17 immediately after a nonzero width and then uses later literal assignments. It distinguishes repeating the most recent zero from retaining a stale nonzero width. An underfull tree decodes through assigned prefixes, and unused auxiliary trees can have zero assignments. |
| Literal and dictionary history | overlap-cross-block, dictionary-window-crossing, new-tables-preserve-history | Literals supply concrete bytes, copies read their own newly appended bytes, and output may pass the 128 KiB dictionary length while a valid distance of exactly 128 KiB remains usable. |
| Repeat state | repeat-rotation, duplicate-new-distance, offset-huffman-low, offset-uniform-low | Four alternative indices, move-to-front behavior, retention of duplicate new distances, and reuse of the actual previous copy length. The long-distance vectors immediately repeat a bonus-bearing new match, then issue a shorter recent-distance match and repeat that too. |
| Length categories | all-length-slot-edges | Every category from 0 to 43 at both suffix endpoints, in both the new-match and recent-distance alphabets. Literal separators make errors in earlier and later lengths independently observable. |
| Distance and bonuses | offset-huffman-low, offset-uniform-low, dictionary-window-crossing, distance-category-edges-64mib | Direct suffix bits, coded nonuniform low bits, the uniform low-nibble case, and both sides of all three length-bonus thresholds. The far-distance probe observes both endpoints of every category from 0 to 51 and reaches exactly 67,108,864 bytes with a declared 64 MiB dictionary. |
| Filter scheduling | delta-pending-across-block, delta-channels-and-raw-history, multiple-pending-delta | Bit-packed descriptor fields with each of the four possible compact integer widths. Forward position is relative to current raw position. A descriptor can precede its data across block boundaries. Adjacent and disjoint filters preserve order. Later matches still see the already filtered region's original raw history. |
| Type 0 | delta-channels-and-raw-history, delta-32-channels, delta-4mib, producer-delta-blake2sp | Channel deinterleaving, modulo byte subtraction, ragged groups, 32 channels, a 4 MiB extent, and a native descriptor for a three-channel 24,576-byte DELTA filter. The producer fixture declares a BLAKE2sp extra record. |
| Types 1 and 2 | x86-type-1, x86-type-2, x86-position-wrap, producer-x86 | E8-only versus E8/E9, absolute member offset and its 24-bit wrap, unsigned operand condition boundaries, little-endian replacement, and an incomplete trailing instruction. The producer sample opens with a 65,536-byte E8 descriptor. |
| Type 3 | arm-absolute-word-offset | Region-relative word stepping, absolute member word position, high-byte selector, modulo-24 underflow, unaffected nonmatching opcodes and trailing partial word. |
| Final verification | All positives and boundary observations below | Exact plaintext hashes establish successful completion. Authored member CRCs, one native BLAKE2sp extra, and independent extraction verify output after filtering. Strict exact-boundary rules are additionally defined by managed-profile policy. |

Each fixture addresses a wire outcome. A broken code assignment, distance choice, overlap copy, filter offset, or field width changes the byte oracle or makes an archive invalid. A valid archive built entirely by one encoder and decoded by the same code would miss common assumptions. Here the native producers exercise an independent compression path, and the two readers compare against explicit synthetic inputs or separately constructed semantic byte sequences. Neither the fixture emitter nor the bounded prefix inspector is a production decoder or a test-only product seam.

## Boundary observations

“Accepts” means that the tested CLI exits successfully. Bytes and exit status are distinct. RAR can write bytes before it reports a CRC failure. bsdtar can likewise write valid prefix bytes before reporting trailing data. Product acceptance derives from the strict specification rather than either CLI's exact error policy.

| Artifact, without observe- prefix | RAR 7.23 | bsdtar 3.8.9 | First managed profile |
| --- | --- | --- | --- |
| header-xor | Fails | Fails | Reject bad header check. |
| reserved-bit-five | Accepts and returns expected bytes | Fails | Reject reserved flag. |
| missing-last-marker | Accepts and returns expected bytes | Accepts and returns expected bytes | Require the final flag. |
| no-first-table | Fails | Fails | Require the first block's tables. |
| trailing-byte | Accepts and returns expected bytes | Returns expected bytes and fails | Require exact packed-area completion. |
| crc-mismatch | Returns bytes and fails | Fails | Reject before publishing any bytes. |
| unpacked-too-small | Accepts after truncating to the declared size | Fails | Reject a write past the declared size. |
| unpacked-too-large | Accepts with fewer bytes than were declared | Returns produced bytes and fails | Reject a short result. |
| partially-announced-code | Accepts and returns expected bytes | Accepts and returns expected bytes | Reject bits beyond the announced body boundary. |
| uninitialized-repeat | Accepts and returns zeros | Accepts and returns zeros | Require initialized history. |
| distance-before-available-history | Accepts and returns the literal followed by zeros | Fails | Require available in-window history. |
| unfinished-filter | Accepts and returns an untransformed byte | Fails | Reject incomplete filters. |
| delta-size-1 through delta-size-3 | Accepts and returns expected DELTA bytes | Fails | DELTA transformation verified in RAR, with the bsdtar compatibility difference recorded. |
| empty-compressed-member | Accepts and returns zero bytes | Accepts and returns zero bytes | A well-formed empty member may use the ordinary verified completion path. The native tools may skip its body in this case. |

## Filter descriptor order

Three supplemental fixtures use the same two disjoint DELTA regions at member offsets 5 and 12. Both descriptors appear at raw position 3. In the forward order both readers returned the same 19 bytes. In the reverse order RAR 7.23 transformed only the later region. It reported the CRC mismatch when the CRC was present and returned the partially transformed bytes successfully when the CRC was absent. Windows bsdtar rejected both reversed variants before returning any bytes. The managed profile rejects a descriptor before the preceding region's end.

| Fixture | Archive SHA-256 | RAR exit | bsdtar exit |
| --- | --- | --- | --- |
| forward-with-crc.rar | 2d72f749bd023ccec9ba2e803038c59bc86277c77d785d415989a9b66e575117 | 0 | 0 |
| reverse-with-crc.rar | a28202a051d54a752dd7adfaa8c3c6e038ae0799da21bc5a93ed663cd105b036 | 3 | 1 |
| reverse-without-crc.rar | 6543db4353605cfb0d0b9fd21aca895c017b2905a399787f6f4ef60852dffaa9 | 0 | 1 |

The [boundary reproducer](../Build/Archives/Rar5Fixtures/probe_profile_boundaries.py) uses both reference tools and writes the member bytes and exit codes to its own evidence directory.

## A known unpacked size with no data checksum

Two archives contain identical 36-byte packed data and declare a 41-byte unpacked size. One file header has a CRC-32 and the other declares no data checksum. RAR 7.23 and Windows bsdtar both extracted the exact plaintext from each, with SHA-256 `97b99bb12b821e989ccfa86a0151dfc02b21fbff0235bb3838ab7f89f3aa0303`. The managed compressed reader requires exact framing and size even when there is no declared checksum.

| Fixture | Archive SHA-256 |
| --- | --- |
| known-size-with-crc32.rar | c85d834963fbd79dbf9c08c05bef8ef142d8dd53485ce34d9e72cfe3aecab0c3 |
| known-size-without-data-checksum.rar | 2583315ac2afd748f953693e61861b2c43b42d06274add786a14ac8c367c58a5 |

## Unresolved rules and limits

- The qualified dictionary ceiling and maximum exercised distance are both 64 MiB. Every category from 0 to 51 has endpoint proof. Categories 52 to 63 and dictionaries above 64 MiB remain outside this profile. The far archive is 10,607 bytes, SHA-256 e7b2566f21fc9505322654fb7f133534f69e3c8222895c62bdb3b6fb9bbdb108. Its plaintext is 67,109,235 bytes, 371 bytes beyond the actual match distance, with SHA-256 26bfbf254fb94aaf914d4cad266c6997197263bd36e78eeab022e32ad956522a. The window test needs an output budget that allows the full 67,109,235-byte result. No large plaintext file accompanies the archive.
- Compression methods share version-0 decoding in all tested fixtures. No tests cover v1, solid members, compressed volume continuations, or encrypted data. These are outside this profile.
- The fixture suite does not determine native behavior for oversubscribed trees, a length run of symbol 16 or 17 at sequence start, or a member with wholly empty main codes. Accepted alphabets and exact count validation are specified. Treat guard behavior as an independent profile contract and preserve rare format interpretations as open until a targeted artifact proves them.
- The maximum native filter queue, the extent limit relative to a small dictionary, extents above 4 MiB, overlapping regions, zero extents, and unknown filter opcodes were not established. Use a finite queue and 4 MiB per-region cap for this profile. Reject overlaps, zero extents and types outside 0–3. The instrumented official producer confirmed DELTA and E8; types 2 and 3 have two-reader proof from authored fixtures.
- Empty compressed-member behavior is measured only at the archive API, since success with zero output cannot establish that a reader consumed the compressed body. Managed completion should still parse it. Native acceptance of missing terminal markers and short bit boundaries is recorded rather than used to infer a looser supported grammar.
- Original source material did not by itself establish these wire rules. Build from the independently verified profile and its fixtures. If future consumer behavior requires an unresolved interpretation, add an independent fixture that distinguishes the alternatives before broadening the contract.

## Reproduction

Use Python 3, a legitimately available RAR command, and a bsdtar build with RAR5 support. The main generator can also run with RAR alone. The baseline ran in the scratch directory under Windows with RAR on WSL Ubuntu and Windows bsdtar as the second executable. Each command requires a separate output directory that does not yet exist.

~~~sh
python3 -B Build/Archives/Rar5Fixtures/generate_fixtures.py \
  --rar /path/to/rar --bsdtar /path/to/bsdtar --out /path/to/scratch/rar5-evidence
python3 -B Build/Archives/Rar5Fixtures/probe_profile_boundaries.py \
  --rar /path/to/rar --bsdtar /path/to/bsdtar --out /path/to/scratch/rar5-boundaries
~~~

The generator exits nonzero if either provided reader fails to verify any positive archive. The fixture files and manifest are suitable for offline consumption by the later implementation tests. Expiring or changing the CLI does not alter the retained archive hashes. If regenerating across operating systems, the outer producer headers may reflect different file attributes. Record the producer version and compare the packed-data hash alongside the full archive hash.
