# Legacy RAR stored envelope and compressed evidence

The [version-29 literal-only profile](LITERAL-V29.md) qualifies one compressed member shape using the same envelope and separate independent replay.

The [names, encryption, comments, self-extraction and links notes](RAR4-SUPPLEMENT.md) describe those parts of the format. Archives made with RAR 6.24 settled some points after they were written:

- Compressed, solid and split encrypted members and encrypted headers work as described.
- A `CMT` service record is compressed on its own with version 29. Bit 0 of its ATTR field marks UTF-16LE text without a byte-order mark. Behind encrypted headers it is encrypted like a member, and its text is padded with zero bytes to a multiple of 16 that the unpacked size and CRC include.
- The compact name form keeps only the low 16 bits of a character outside the basic plane. The macOS build derives keys from passwords with the same loss, so section 2 does not cover such passwords there.
- An archive with a recovery record has main-header flag `0x0040` and an `RR` service record.
- With encrypted headers, the volume CRC in the end record covers the bytes up to the salt of that record.

The [window and volume notes](RAR4-WINDOWS-AND-VOLUMES.md) cover distances up to 4 MiB, dictionary codes, solid groups and volume sets with mixed members.

The [filter notes](RAR4-FILTERS.md) cover the commands and transforms RAR 6.24 uses for programs, tables, audio and bitmaps.

The [PPMd block notes](RAR4-PPMD.md) cover the text blocks of the same members: their headers, escape codes and what carries over between blocks and members.

This is a Phase 1 clean-room handoff for a separate implementation owner. The research used RARLAB documentation, producer binaries, independent command-line observations, Python's standard CRC-32, and original synthetic payloads. The Python scripts inventory the envelope and mutate declared fields for negative controls. They contain no legacy compression decoder. No reference codec source was read or used.

## Tools and authoritative descriptions

- RARLAB's **RAR 4.00 Technical Information**, sections `RAR archive file format,` `Block Formats,` and `Other information,` documents little-endian block fields, common flags, working offsets, directory dictionary code, method tags and reflected CRC polynomial. Debian preserves the vendor-distributed text. [RAR 4.00 Technical Information](https://sources.debian.org/src/rar/2:4.0.b3-1/technote.txt/#L305)
- The vendor's **RAR 3.30 Technical Information**, `Archive header` and `File header,` documents new volume naming and first-volume bit, split/solid bits, the 64 KiB to 4 MiB dictionary encoding and high size fields. [RAR 3.30 Technical Information](https://sources.debian.org/src/rar/3.30-2/technote.txt#L401)
- The vendor's **RAR 2.50 Technical Information** is included as `TECHNOTE.TXT` in the official bundle. See lines 86–205 and 340–355 in the distributed note. The same bundle's `RAR.TXT` documents multimedia mode and the DOS 64 KiB dictionary. [RARLAB DOS RAR 2.50 bundle](https://www.rarlab.com/rar/rar250.exe)
- The vendor's **RAR 2.90** Linux self-extracting archive carries `technote.txt` and `rar.txt.` The verification CLI extracted those as documentation without running the self-extracting stub. [RARLAB Linux RAR 2.90 bundle](https://www.rarlab.com/rar/rarlnx29.sfx)
- RARLAB RAR 6.24's distributed `rar.txt` documents `-ma4,` `-mc,` `-md,` `-s<N>,` and `-vn.` Relevant local sections begin at lines 1413, 1425, 1531, 2044, and 2506. RARLAB's 7.00 release note records removal of RAR4 creation and retention of extraction. RAR 7.23 reproduced the boundary with `Unknown option: ma4` and exit 7. Default 7.23 output had marker `526172211a070100.` [RAR 6.24 CLI bundle](https://www.rarlab.com/rar/rarlinux-x64-624.tar.gz) · [RARLAB release notes](https://www.rarlab.com/rarnew.htm)
- The producer executables reporting 3.30 and 4.20 are retained Debian binary packages. RAR 3.30 ran with a task-local Ubuntu i386 libstdc++5. The official 16-bit RAR 2.50 executable ran with explicitly headless DOSBox 0.74-3. RAR 2.90 ran on a WSL-native temporary directory because its historical 32-bit file stat interface could not read the observed NTFS/DrvFS inode identifiers. [Debian historical binary package archive](https://archive.debian.org/debian/pool/non-free/r/rar/) · [Ubuntu libstdc++5 package](https://packages.ubuntu.com/noble/i386/libstdc%2B%2B5)

| Tool | Executable SHA-256 |
| --- | --- |
| RAR 2.50 DOS | 426b45982a6a675d149f7ef3cbd3ad3171234c187cb633891c066aa819259651 |
| RAR 2.90 Linux | 9e05fbc715babc33abd14d8e905244b3f099dd398d697aa0ae8b86f10e7d1946 |
| RAR 3.30 Linux | 16442919bcd6de876ad83b710e59f42b35e43f13fbfe0544a43091b94db6571a |
| RAR 4.20 Linux | 821577f2eacb77c0bc2748e1fed7ac36d0a157e58b6546ce9008c2eb648113e2 |
| RAR 6.24 Linux | 71ab9088d575e438d243672fcc6d36d2f9a39f5a8d4d26e998129cea12dbf682 |
| RAR 7.23 Linux | 56c3c4fd46faa7a9f52264d30cb96813e19ec7c4587d9f18424d7e909cf78555 |
| 7-Zip (z) 26.06 Linux | f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5 |
| Windows bsdtar 3.8.9, libarchive 3.8.9 | a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e |

## Stored records

The verified legacy marker is `52 61 72 21 1a 07 00.` The marker follows its fixed signature rule. Each observed file begins directly with this marker, followed by main header type `0x73.` Subsequent block coordinates are relative to the beginning of each volume.

| Header offset | Field |
| --- | --- |
| 0 | uint16, low sixteen bits of reflected CRC-32 over the applicable header range |
| 2 | uint8 type, including main `0x73,` file `0x74,` and observed end-of-archive `0x7b` |
| 3 | uint16 header flags |
| 5 | uint16 header size, including these first seven bytes |
| 7 | File uint32 low packed size. For generic long blocks the `0x8000` flag announces an added uint32 data size field. |
| 11 | File uint32 low unpacked size |
| 15 | File uint8 host OS |
| 16 | File uint32 CRC |
| 20 | File uint32 DOS timestamp |
| 24 | File uint8 minimum unpack version |
| 25 | File uint8 compression method, `0x30` for Store and `0x31` through `0x35` for the documented compression strength choices |
| 26 | File uint16 name byte length |
| 28 | File uint32 host attributes |
| 32 and following | `0x0100` file flag adds the packed and unpacked high uint32 values first. The filename follows. Optional profile extensions follow the filename. |

All integers are little endian. Positive ordinary file, directory, main and end headers used `zlib.crc32(header[2:headerSize]) & 0xffff.` Main header base size is 13 with six reserved bytes. The vendor notes exceptions for old embedded comments. Their CRC coverage and parsing are outside this packet. Files choose their packed extent independent of the filename length. The data starts after the complete header and consumes the declared packed size. Keep arithmetic bounded when admitting names, optional fields, skip extents and payload starts.

The observed ordinary ASCII filename bytes correspond to the listed name, with backslash separators even from the Linux producer. The directory uses dictionary bits `0xe0,` both declared lengths zero and mode `0x000041ff` in the Unix attributes. The positive directory header also has bit `0x1000` and high-precision time extras. A separate Polish-letter specimen `żółć.txt` has bit `0x0200` and a name field containing fallback bytes, a zero separator, and encoded tail. RAR 7.23 and 7-Zip recover the name and bytes. Windows bsdtar lists a degraded name for that specimen and cannot select it by its authored name. The Unicode transform, general legacy host code-page selection, legacy comments, links, service records, encrypted blocks and SFX are outside the verified initial profile. Unicode can remain explicitly unsupported while byte-oriented safe ASCII inventory proceeds.

The `0x1000` file flag places a little-endian uint16 descriptor immediately after the name. Read its four nibbles from high to low. A nibble with bit 3 set requires the number of fractional bytes in its low two bits. Present slots after the first also require four DOS timestamp bytes. The first slot uses the base file header's DOS timestamp. Bit 2 alters the time value without changing the extent. RAR 6.24 produced the retained `0xfbb0` fixture with all three initial slots and their fractions. A synthetic fourth-slot extent was read by RAR 7.23 and bsdtar. The managed profile validates the field extents and compares the base header's DOS time across split parts. [RARLAB's extended-time flag description](https://sources.debian.org/src/rar/2:4.0.b3-1/technote.txt/#L495)

With method `0x30,` a complete standalone payload has identical packed and raw bytes, matching sizes, and the file CRC equals reflected CRC-32 of those bytes. The observed empty directory declares CRC zero. Method `0x30` used minimum unpack version 20 for all qualified producers. This header value cannot by itself decide whether the archive came from a 2.x binary or a later RAR4 writer.

## Split members and volume boundaries

- **New naming.** RAR 6.24 produced `vol.part1.rar` and successors, and `wide.part01.rar` through `wide.part14.rar` when 14 physical volumes were needed. Main header flags were `0x0111` first and `0x0011` later. RAR 7.23 and 7-Zip recover exact payloads from the first volume of both sets. Preserve the observed numeric width and bounded contiguous sequence. The first volume's pathname index is 1, while the observed footer ordinal is 0.
- **Old naming.** RAR 6.24 and 4.20 produced `vol.rar,` `vol.r00,` `vol.r01,` and `vol.r02.` Main flags were `0x0101` first and `0x0001` later. RAR 3.30 produced the same names without any numeric footer field. RAR 2.50 DOS produced uppercase extensions with `0x0001` on all volumes and no end header in any of them. A RAR 2.50 reader cannot require first-volume bit `0x0100` or an end marker. The observed old naming range covers `r00` through `r02.` The vendor 6.24 documentation gives `r00` through `r99.`
- RAR 6.24 with `-ma4 -m0 -s- -ts- -vn -v32768b` also produced `backup.part1.rar` and the matching old-style successors `backup.part1.r00` through `backup.part1.r02`. RAR 7.23 and 7-Zip 26.06 recovered the stored payload exactly. Use the complete shared stem to check the sequence and the main header to validate the naming scheme.
- A logical file's initial split header has split-after bit `0x0002,` intermediate records have both bits `0x0003,` and the terminal record has split-before bit `0x0001.` All observed parts repeat the total unpacked size. Each packed size describes only the local physical payload. A nonterminal file CRC covers its local packed bytes, including in the observed compressed version-29 set. The terminal file CRC covers the complete uncompressed logical file. The retained `split/` fixture has physical packed lengths 32,688, 32,688, 32,688 and 7,536, all naming a 105,600-byte logical file.
- A zero-length **terminal** part exists in genuine RAR 2.50 output. The retained `dos/` fixture stores all 32,711 bytes of the first file in `VOL.RAR` with split-after set. `VOL.R00` opens with a zero-packed-byte terminal record for that member, then a different complete member. Both recognizers recover both files. Walk the continuation flags even when the accumulated bytes already equal the logical size. Do not equate an empty terminal part with a directory.
- A volume boundary can occur **between** complete files. The retained `border/` fixture has a standalone A in part 1, a standalone B in part 2, and the next-volume signal only in part 1's footer. Both complete files have neither split bit. Listing a chain cannot stop at the first complete member or at the first volume with no open split member.
- Typical RAR 6.24 and 4.20 ends had flags `0x400f` on nonterminal and `0x400e` on terminal volumes. Observed footer flags `0x0001,` `0x0002,` `0x0004,` and `0x0008` correspond to continuation, whole-volume CRC, seven reserved zero bytes, and uint16 zero-based ordinal. The measured field order is CRC at offset 7, optional ordinal next, and seven zero bytes last. RAR 3.30 old naming ends use `0x4007`/`0x4006` and omit the ordinal. The whole-volume CRC computes over volume bytes from the marker through the byte just before the end header. The end header's normal CRC16 separately covers its typed fields. These interpretations are derived from headers and independent CRC calculations. Observed standalone newer archives use `0x4000` and length 7.
- Genuine RAR 2.50 uses exact EOF at the last block rather than `0x7b.` In the tested volume profile, an unfinished split record requires the successor even at exact physical EOF. RAR 6.24 standalone Store and RAR 2.50 standalone Store share the version-20 member tag, so this tag cannot distinguish a valid end-less older archive from a modern file whose entire terminal block vanished at a clean boundary. States where a legacy next volume could be missing without an open split record are outside the observed profile.
- Main/file/end extent and member CRC failures warrant failure before publication. For a strict managed volume reader, require expected coordinates and the represented member identity across parts, coherent flags and repeated metadata, compare every intermediate packed CRC and the terminal full CRC, and reject missing continuations. Validation of represented optional whole-volume CRC and index is an explicit product policy decision. Neither our RAR 7.23 nor our 7-Zip run rejected isolated corruption of these optional footer fields. The same two readers accepted a continuation name and raw-size mismatch with otherwise repaired CRCs. Their permissiveness should not substitute for product identity checks.

## Independent observations and negative controls

RAR 7.23 and 7-Zip 26.06 recovered complete stored, legacy and modern split, regular compressed, solid and PPM witnesses to exact source bytes where reported. The retained fixture replay checks complete output lengths and SHA-256 values against both readers. 7-Zip supplied useful inventory listings. The current RAR quiet list command preserves status and suppresses the printed inventory. Windows bsdtar supplied an extra exact-output positive observer for standalone Store, version-29 general and PPM payloads. It did not recover tested multipart sets, version-20 compressed data or the tested solid continuation. Its stored stdout mode also accepted a bad file CRC and modified Store payload. Therefore the exact-byte comparisons and RAR/7-Zip exit status carry independent evidence that a bare bsdtar success cannot provide.

| Isolated change | RAR 7.23 | 7-Zip 26.06 |
| --- | --- | --- |
| Main/file/end header checksum | Fails with status 3, sometimes after stdout | Fails with status 2 |
| Final decoded file CRC, with both enclosing CRCs repaired | Fails with status 3 | Fails with status 2 |
| Nonterminal file packed CRC, with both enclosing CRCs repaired | Reports packed checksum warning, returns 0 | Fails with status 2 |
| Footer's volume data CRC or index, with end header CRC repaired | Accepts | Accepts |
| Declared successor absent, both naming schemes | Fails with status 6 after partial stdout | Fails with status 2 after partial stdout |

Passing correct bytes through stdout is insufficient if the command also reports damage, and a late failure can happen after all bytes were emitted. A direct middle-volume open also behaves differently in vendor tools. RAR 7.23 automatically locates the first volume for tested names and succeeds; 7-Zip returns partial output with a failure. A first-volume admission requirement is an explicit product choice.

| Synthetic payload | Bytes | SHA-256 |
| --- | --- | --- |
| Stored FULL.BIN | 105,600 | 3198d9143bc8deede4df4fd034d55db0dd6c6dc11fe96303b77c50250a536b66 |
| Repeated A.BIN/B.BIN | 47,360 | a74e4f0b875e82809c62fb7b3fa47b0e6cfbae6d2d95f2b5e3190e2bd2601594 |
| Text compression fixture | 114,688 | 148542409a867b58b5764e7957ae693db6cb6a461ed6e1cee191cd650427f6b9 |
| Compressed spanning SPREAD.BIN | 148,400 | 76a6101429cb1c73bba3f72da464db21bea56c50b4b5fedfed4d9adca34d1df6 |
| RAR 2.50 forced multimedia AUDIO.BIN | 24,000 | 6d16aa5c791af657d7deab9c256fa85bf49e4ac006ca5ec0791ac743a1f00848 |

## Compressed and solid behavior

Verified behavior is limited to the envelope, source/decoded bytes, and producer controls:

- RAR 2.50 DOS emits method `0x33` with minimum unpack version 20 for general, solid and forced multimedia witnesses. Both RAR 7.23 and 7-Zip decode each to its SHA-256. Ordinary and forced multimedia can share the same file header method and decoder version. For the original repeated data, general independent packing uses 23,885 bytes and the second solid member uses 51 bytes for the same 47,360 raw bytes.
- RAR 3.30, 4.20, and 6.24 with `-ma4` emit method `0x33` and minimum unpack version 29 for the qualified general and solid witnesses. The matching version-29 RAR 6.24 `-mc-` and `-mc6:2t+` text witnesses share method and version. The general specimen uses 201 packed bytes, beginning `08c1414c,` and the forced PPM specimen uses 77 bytes, beginning `e501ff4f.` The vendor flag documents the producer control. The differing raw bytes do not establish a general bit classifier.
- The observed solid archive sets main bit `0x0008.` Starts have the per-file `0x0010` bit clear. Continuations have it set. RAR 6.24 `-s2` produced the sequence clear/set/clear/set. Each clear member packed to 23,934 bytes and each dependent member to 137 bytes. So folder-wide solid metadata cannot by itself group all members. The 2.50, 2.90, 3.30, 4.20, and 6.24 witnesses all verify dependent output and verify the final CRC for that output. Decode predecessor data in authored order for a future supported solid profile rather than assuming a requested member starts an independent compressed stream.
- Concatenated packed chunks of a version-29 split member are physically identified and have one terminal raw checksum. The observations do not show whether an internal codec state or an entropy block crosses a specific split coordinate.

A future independent compressed wire packet still needs version-specific bit order and alignment, block framing and transition markers, entropy alphabet and repeat code construction, match/length/distance and dictionary resets, solid inheritance of entropy and coding models beyond history, PPM and multimedia mode signaling and arithmetic, VM/filter wire and resets, end/size rules, exact packed consumption, compatibility variants, historical unpack versions 15/26, and corruption and resource boundary cases. None of those should be inferred from similar RAR5 code or from a mode indicator in one input. Producer release `2.00` was unavailable at the tested official URL. The native 2.50 witness verifies on-wire unpack version 20. The retained `stored-290.rar` fixture records the Linux 2.90 Store envelope.

The qualified next implementation scope is passive inventory and verified Store reads and extraction. Keep method `0x31` to `0x35` inspectable as compressed metadata, with unsupported reads until each wire grammar is qualified. Preserve whole logical integrity and atomic publication. This packet establishes no shipping-code behavior.

## Replay retained fixtures

The [test corpus](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/README.md)
retains the qualified original synthetic inputs, member hashes and corruption
controls. `verify-fixtures.py` checks every retained archive SHA-256 and compares
complete member output against both RARLAB RAR 7.23 and 7-Zip 26.06.

```sh
python3 -B verify-fixtures.py /path/to/IndependentRarLegacy \
  --rar /path/to/rar --seven-zip /path/to/7zz
```

The original producer observations include 50 cases, 121 physical envelopes and
458 command outcomes with five fixture manifests. The Windows bsdtar observer
corroborated standalone output. The inherited DOS case uses the retained
original producer bytes. The replay does not install or run the historical
producers.
