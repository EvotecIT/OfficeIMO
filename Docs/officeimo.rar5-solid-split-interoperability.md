# RAR5 solid archives and split-volume interoperability

The [solid and split-volume specification](officeimo.rar5-solid-split-specification.md) defines the managed profile. The fixtures extend the [compressed-member evidence](officeimo.rar5-interoperability.md) with deterministic inputs for solid state and split data. The [reference manifest](../Build/Archives/Rar5SolidSplitFixtures/reference-sha256.json) pins archive, generated manifest and tool hashes. The replay writes fixtures and detailed results to a scratch directory.

## Producer results and key discriminators

The producer emits ten native archive sets with 29 logical files. RAR and 7-Zip return the exact expected bytes for every file. The bsdtar probe supplies one archive filename. Supply the complete ordered list to the independent libarchive API for a meaningful multi-volume check.

| Contract | Evidence | Result |
| --- | --- | --- |
| Methods 1–5 use the same solid continuation rule | solid-m1 through solid-m5 | All three CLIs return exact bytes for each of the 15 selected members. The marker appears on the second and third compressed files. |
| A selected file needs its immediate group, not earlier groups | reset-after-two, native-second-group-only, native-second-group-without-starter | Native -s2 yields clear/set/clear/set. All readers match c.bin and d.bin with only that group present. RAR, bsdtar and 7-Zip fail d.bin when c.bin is removed. |
| Initial tables and match state can come from an indispensable predecessor | solid-tables-and-state, missing-solid-predecessor, solid-state-with-new-tables, carry-third-recent-distance | The selected z.bin equals hex 66645a with reused or fresh tables over the same match history. Deleting a.bin prevents extraction. A separate recent-index selection yields hex 5a5a and distinguishes the third cached distance from the newer alternatives. |
| Stored data is invisible to compression | solid-interleaved, stored-interleave-skips, stored-interleave-incorporates | Method-0 b.bin remains readable. z.bin matches the compressed predecessor's history and its unmodified recent state. Checks calculated as if the stored bytes entered the window fail. |
| Empty compressed data installs tables and retains earlier matches | solid-interleaved, empty-installs-tables, empty-installs-tables-and-retains-last | RAR, 7-Zip and Windows bsdtar 3.8.9 return exact empty and downstream members. The last-match variant returns z.bin hex 66645a. Ubuntu libarchive 3.7.2 whole-archive reads fail after the preceding files. Preserve that version/path difference. |
| Raw history and member-local filter coordinates | carry-raw-filter-history, solid-filter-local-position | All three CLIs and explicit-volume libarchive match raw history hex fffefdfc even after filtered output hex 0103060a. x86 output hex 686472e81c000000 uses the current member's origin. |
| Capacity stays fixed until a non-solid starter | window-unchanged-512k, window-shrink-within-new-cap, window-shrink-above-new-cap, reset-to-larger-window | A 512 KiB starter's valid history remains after a 256 KiB successor declaration. A 300,001-byte copy returns hex 0506070809. Reset to a fresh 512 KiB starter succeeds after an unrelated 128 KiB member. |
| Compressed split input is a continuous packed stream with two checksum domains | split-crc, split-blake | Both native sets contain 8,200-byte a.bin with SHA-256 fa19b87363d03c6d7702b20c00ac6aa8029813b59ac53f57efb9e042d2bf84b6. All physical part checks and final logical checks match independent calculations. Explicit libarchive 3.7.2, RAR and 7-Zip return the same output. |
| Parts can interrupt a packed header, tables or code | split-through-header-tables-data, split-only-header, split-only-table, split-only-literal-code | RAR and 7-Zip accept exact independently authored cuts at packed offsets 1, 5 and 24. Offset 24 lands at body bit 168 inside literal code main[20], which occupies [164,169). Each returns 193 bytes SHA-256 84c167a6a5a30d845e4ab0720c6745ee941f8211e64e204b2912ad3ed4769c91. Explicit Ubuntu libarchive fails these tiny constructed cases, even though it accepts both native split sets. |
| Solid state spans complete physical sets | solid-split-crc | The eight-volume native set contains a split group starter a.bin, a split solid continuation b.bin whose first block reuses tables, and an unsplit continuation c.bin after b.bin closes. RAR, 7-Zip and explicit libarchive return all three exact outputs. |

For the combined case, a.bin is 6,000 bytes, SHA-256 208af139e6d54c2d9d18af19f42626362368bf088e5c8c4afc3fa1deac396eae. b.bin is 10,000 bytes, SHA-256 be801ae530226d8453536a8dc89e45f741b969489b2bf455c3aac93e104c72c4. c.bin is 2,050 bytes, SHA-256 45f8d230a2c3eccf39d3c7cb4f55ea41e56a4d6ff8c825a9c19b4cf1e42faa34. The cuts in b.bin occur at packed offsets 291, 1,436, 2,581 and 3,726 inside its single 4,328-byte block. All eight physical paths are passed in order to the API. Opening one filename with Windows bsdtar is not equivalent to this test.

## Scope decisions and reader differences

- A solid successor that increases the dictionary declaration was rejected by RAR even when its actual match fit the old window. For 256→512 KiB with distance 260,001, RAR exits 8 and 7-Zip exits 2, while both libarchive interfaces tested produced the expected bytes. Distance 300,001 fails all tested readers in this layout. Strict qualification keeps the starter's capacity. A smaller continuation declaration is supported and keeps the larger group window.
- A stored regular record with a clear solid bit followed by a dependent member is an authored difference. RAR and both libarchive interfaces tested preserve state. 7-Zip rejects the dependent continuation. All native interleaved producer records use the set bit. The first strict profile excludes carrying a compressed dependency across a clear-bit stored record.
- Filter completion is checked before moving to the next member. Three CLIs permissively return a predecessor with an unfinished filter and abandon that filter at the boundary. The strict profile rejects this predecessor. When valid, each completed filter only modifies that member's delivered bytes.
- The separate directory and unknown-service fixtures have deliberately minimal headers. Native RAR passed both, Windows bsdtar passed the directory continuation, and 7-Zip passed the unknown-service continuation. Older explicit libarchive rejected both minimal metadata cases. The profile uses established directory metadata handling and adds no service decoding. It does not claim general cross-tool behavior for unusual interleaved service records.
- The two-volume artificial cuts at offsets 1, 5 and 24 have independent fixture source and exact plaintext, but only RAR-ancestry readers accept them in this matrix. Ubuntu libarchive 3.7.2 fails the compressed-header cut with a block checksum error and the other two with a header CRC error. Treat these as precise compatibility observations. Independent libarchive confirms physical concatenation and the exact native sets with ordinary cuts inside compressed-block bodies.
- RAR 7.23 ignores the deliberately changed intermediate packed CRC in the tiny split control and exits 0 with exact bytes. 7-Zip emits the bytes but exits 2. Strict check-before-publication requires rejecting the bad piece. Native CRC and BLAKE2sp integrity domains were independently evaluated for every declared record and match RARLAB's published format.
- Archive encryption, unknown unpacked size, version 1, larger dictionaries, codec continuation across unsupported records, unframed compressed empty data, and service-specific compression remain outside qualification. The tests validate ordinary volume sequencing and internal part identity on producer sets. They do not attempt to mimic all recovery logic or native tolerance of malformed volume metadata.

Flags named canonical_positive in authored manifests indicate that the fixture driver must verify exact output and successful RAR archive testing at generation time. The false value includes competing interpretations, deliberately divergent probes, and requested failures. Use the per-reader exit, size and digest rather than treating that label as the eventual profile verdict.

## Source and tool fingerprints

| Item | SHA-256 or revision | Use |
| --- | --- | --- |
| [OfficeIMO baseline wire proof](https://github.com/EvotecIT/OfficeIMO/tree/04bff247674d17c5836ea4660c13e958c1660f11/Build/Archives/Rar5Fixtures) | Commit 04bff247674d17c5836ea4660c13e958c1660f11. Helper SHA-256 3f0c19ef71c6b4079d37540a28d3e46b78b91564eb699cfc568e1fd77b39153d | Reused project-authored fixture emitters and byte-level hypotheses established by the merged qualification. |
| [RARLAB format note](https://www.rarlab.com/technote.htm) | 37fe890e2c02c4d3bc6f5e8c617f368175ebbb924e0608c52a99b986cea4dc96 | Published outer records, flags and integrity domains. |
| [RARLAB license](https://www.rarlab.com/license.htm) | 370d2961ca494ba887baeee544253bd6c0e1185d5acbed3b62623af3b428668c | Published terms reviewed alongside the bundled Linux license. |
| [RAR 7.23 Linux x64 package](https://www.rarlab.com/rar/rarlinux-x64-723.tar.gz) | Package 759b4b6aa0d9f77131882162951193f3a0e54bf60e1d8dc4255aa308accab588. Binary 56c3c4fd46faa7a9f52264d30cb96813e19ec7c4587d9f18424d7e909cf78555 | Producer a and reference t/p through documented CLI on synthetic inputs. |
| Windows bsdtar 3.8.9 | a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e | Independent selected-member stdout on one supplied archive filename. |
| Ubuntu libarchive 3.7.2 | 2d8605282b26359a0994017373bff09fc7c9a6ed9ab7e1a4fd980b8ffcf1cd40 | Independent wrapper calls documented archive_read_open_filenames and reads each member without extraction to disk. |
| [7-Zip 26.06 Linux x64](https://github.com/ip7z/7zip/releases/tag/26.06) | Package 2b539cf067b2ad48e1baa5093dbaa8818b73542d1222a0ffde9dc5f2922ea62e. Binary f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5 | Secondary black-box corroboration through t and x -so. Its RAR decoder is derived from UnRAR. [7-Zip license](https://www.7-zip.org/license.txt) |

The authored fixtures derive from the published container note, the pinned project wire qualification, and independently predicted plaintext. The split verifier computes CRC-32 using Python and BLAKE2sp with Python's BLAKE2s parameters and explicit lanes over the published domain. This work invokes executables through normal archive commands. It did not open third-party implementation source or inspect binary instructions. Proprietary and third-party oracle binaries are not included in the handoff corpus.

The fixtures check exact bytes and success or failure through archive readers. Resetting tables too soon, using filtered history, absorbing stored data, missing a predecessor, or restarting the codec at a volume boundary changes the output digest or invalidates the member. These cases exercise state between members and across physical parts.

## Reproducing the evidence

Run [replay.py](../Build/Archives/Rar5SolidSplitFixtures/replay.py) from a checkout with Python 3.9 or later, assertions enabled, and the four tools listed above. The reference run used Ubuntu under WSL and Windows bsdtar. Use a new scratch directory outside the checkout. The command checks each tool's SHA-256 before creating that directory.

~~~bash
python3 Build/Archives/Rar5SolidSplitFixtures/replay.py \
  --scratch /tmp/officeimo-rar5-solid-split \
  --rar /path/to/rar \
  --bsdtar /mnt/c/Windows/System32/tar.exe \
  --seven-zip /path/to/7zz \
  --libarchive /lib/x86_64-linux-gnu/libarchive.so.13
~~~

The replay regenerates 83 archive files and six manifests with reader exits, exact member hashes, and bit traces. It compares all 89 files with the checked-in reference hashes and reports any missing, extra or different file. It leaves the scratch files available for inspection. Different producer host attributes or reader versions can change these exact hashes.
