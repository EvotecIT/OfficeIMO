# Legacy RAR fixture provenance

These archives contain original synthetic text and byte sequences. The reference producers and independent readers were operated as binaries. SHA256SUMS identifies the exact retained archive bytes.

- stored-290.rar came from the RAR 2.90 Linux producer in Store mode. The expected FULL.BIN has 105,600 bytes and SHA-256 3198d9143bc8deede4df4fd034d55db0dd6c6dc11fe96303b77c50250a536b66.
- dos/ contains a native RAR 2.50 DOS old-naming pair with no end records. Its second volume begins with a zero-packed-byte terminal part for A.BIN before B.BIN. Extracted A.BIN and B.BIN hashes are e11c7e74bc49bfba7de4e4334ce77ef45349d4acdb40c57b736cacdf99d4036a and e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d.
- border/ contains RAR 6.24 legacy Store volumes whose boundary occurs between complete members. The only successor signal is the first footer. Extracted A.BIN and B.BIN hashes are 34c1a80727ae15dffe7561e73507e4e006e6799867fbb66e273b6deeecee2588 and e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d.
- split/ is a RAR 6.24 legacy Store set using new volume names. Its exact FULL.BIN matches the standalone expected payload.
- compressed-624.rar is RAR 6.24 legacy method 0x33. Its 114,688 source bytes have SHA-256 148542409a867b58b5764e7957ae693db6cb6a461ed6e1cee191cd650427f6b9. This fixture exercises a 128 KiB dictionary declaration and verified reads.
- extended-time-624.rar was produced by RAR 6.24 with `a -cfg- -idq -ep1 -ma4 -m0 -s- -ts+ extended-time-624.rar FULL.BIN`. The 19 source bytes are ASCII `RAR4 extended time` followed by LF. The `0xfbb0` descriptor covers modification, creation and access time slots with three fraction bytes apiece. The source access and modification times were set to 1577836802345678900 and 1577836801123456700 nanoseconds since the Unix epoch, respectively. The native producer captured the filesystem creation/change timestamp at generation.
- executable-624.rar was produced on Linux by RAR 6.24 with `a -cfg- -idq -ep1 -ma4 -m0 -s- -ts- executable-624.rar MODE.BIN`. The source mode is `0741` and the modification time is 1577836800 seconds since the Unix epoch. The 15 source bytes are ASCII `RAR4 Unix mode` followed by LF. The file header records Unix host 3 and attributes `0x81e1`.
- `reader-stored-624.rar` was produced on Linux by RAR 6.24 using `rar a -cfg- -idq -ep1 -ma4 -m0 -s- -ts- reader-stored-624.rar notes.txt` with UTC, mode `0644` and modification time 1577836800. The source is the 53-byte ASCII sentence `A stored legacy RAR note reaches the document reader.` without a final newline. Windows bsdtar independently recovered those exact bytes with SHA-256 `728984386f05b48b08671b99501b87ff85490175fc4c58a1562185add4735fa0`.
- controls/ retains a damaged main header, a damaged standalone payload, and separately altered split-set volume number, continuation name, intermediate CRC, final CRC and whole-volume CRC. These split controls replace the corresponding unchanged split/ volume.
- truncated-time-descriptor.rar keeps one byte of the extended-time descriptor. truncated-time-fraction.rar removes the final fraction byte. Both controls adjust the file header size and reseal its CRC with standard CRC-32, truncated to 16 bits. Packed bytes and the member CRC match extended-time-624.rar.
- bad-border-volume-crc.part2.rar flips the second border volume's represented data CRC and recomputes only its end-header CRC. unmarked-old-last.r00 uses the same native member bytes as the second border volume with the main and end headers expressed in the observed RAR 3.30 old-naming form and resealed with independent CRC-32. The second control retains no first-volume or ordinal marker.

RAR 7.23 and 7-Zip (z) 26.06 independently extracted matching stored originals from the first authored volumes. [RARLAB's legacy technical note](https://sources.debian.org/src/rar/2:4.0.b3-1/technote.txt/) describes the block envelope.

## Compression levels and volume boundaries

`levels/level1.rar` through `levels/level5.rar` were written with RAR 6.24
in RAR4 mode. Each contains the same 2,048 bytes. The compression method
increases from 0x31 through 0x35 while the unpack version stays at 29.
`levels/distance.rar` repeats a 1,024-byte block after 70,000 filler bytes.
The [fixture generator](../../../../Build/Archives/New-RarDictionaryFixtures.py)
also creates the RAR5 128 MiB declaration with two matching blocks 65 MiB
apart. It checks each file with UnRAR and compares the output to the original.

`split-compressed-v29/seam` is a constructed pair. The two compressed
records come unchanged from `multi-nonsolid-v29/native-mixed.rar`. Each
volume uses its corresponding header from the native new-naming set and
a 13-byte end block with the volume CRC and index. UnRAR 7.30 verifies
both volumes, including the transition between complete members.

`rar624/` holds archives made with RAR 6.24 on macOS (`rar a -ma4 -ep -md64k`)
from three synthetic files: `text.txt` (17,403 bytes), `second.txt` (14,477
bytes) and `noise.bin` (6,000 bytes). RAR's own test command accepted each one.
The password is `secret` except in `p-long60.rar` (60 characters) and
`p-unicode.rar`. `hp-solid-split` has encrypted headers, a solid group and four
volumes. `rr.rar` has a recovery record, `cmt-utf16.rar` and `cmt-hp.rar` an
archive comment, and `link.rar` a symbolic link.

`p-unicode.rar` was made with the password `zażółć😀`, but its key comes from
`zażółć` followed by the single unit `F600`. This RAR build kept only the low 16
bits of the last character.

`framing/` holds small constructed archives with stored members. They cover
name forms, headers and block types that the RAR 6.24 files don't contain.
7-Zip 26.06 read the valid ones. `bad-wrong-key.rar` holds data encrypted with
another key than its header describes. The layouts are described in the
[format notes](../../../../Build/Archives/RarLegacy/RAR4-SUPPLEMENT.md).

`everyday/` covers windows up to 4 MiB and volume sets with mixed members. RAR
6.24 made `Vn0` (plain), `Vsh0` (solid, encrypted headers), both `zero-tail`
sets and `service-X` from synthetic files; the password is `secret`. The other
archives are constructed. `distances.rar` uses the first and last distance of
every slot from 10 to 59. RAR's own test command accepts them all except
`solid-first-code-small.rar` and `dictionary-256k-past-edge.rar`, which use a
distance beyond their window. The rules are in the
[window and volume notes](../../../../Build/Archives/RarLegacy/RAR4-WINDOWS-AND-VOLUMES.md).

`filters/` covers filtered members. RAR 6.24 made them from synthetic files with
relative calls, record tables, tones and gradients; the password is `secret`.
`forced-delta-e8.rar` used `-mca- -mce+`. The `refuse-` archives are constructed,
and RAR's own test command rejects them. `transforms.json` lists raw and final
bytes for each transform; RAR accepted a constructed archive for every case. The
rules are in the [filter notes](../../../../Build/Archives/RarLegacy/RAR4-FILTERS.md).

`ppmd/` holds small constructed archives with PPMd blocks. `solid.rar` is a solid
group that uses every escape code, a filter command among them, goes on with
a model in a second block and in the next member, changes to the LZ block of
`levels/level3.rar` and starts a second model of order 22. `password.rar` holds the same members
encrypted (`secret`) and `split.part1.rar` to `split.part3.rar` split across volumes.
In `keep-table.rar` an LZ block after PPMd asks to keep a table that doesn't exist
yet. 7-Zip 26.01 and SharpCompress 0.50.12 decode them to the same bytes, except that the
split set was checked with 7-Zip only. The rules are in the
[PPMd block notes](../../../../Build/Archives/RarLegacy/RAR4-PPMD.md).
