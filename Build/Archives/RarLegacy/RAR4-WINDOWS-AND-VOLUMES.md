# RAR 4 windows up to 4 MiB and mixed volume sets

This continues the [names, encryption and links notes](RAR4-SUPPLEMENT.md) and
the version-29 LZ, solid and split-volume notes in this folder. The samples
named below are test fixtures where the
[fixture list](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/README.md)
includes them.

Evidence tags:

- **[RAR]** RAR 6.24 for macOS accepts or rejects a constructed archive that
  depends on the rule.
- **[native]** Seen in archives made by RAR 6.24, checked field by field or
  decoded to the member's CRC-32.
- **[advice]** A recommendation, not an observed rule.

## 1. Distances and windows up to 4 MiB

### 1.1 Distance slots

The existing progression continues to slot 35, then the width stays level twice.

| Slots | Extra bits | Distances |
| --- | --- | --- |
| 0-3 | 0 | 1-4 |
| 4-35 | `1 + floor((slot - 4) / 2)`, so 1 up to 16 | 5-262,144 |
| 36-47 | 16 | 262,145-1,048,576 |
| 48-59 | 18 | 1,048,577-4,194,304 |

The base is 1 for slot 0 and grows by `2^width` at each slot:

| Slot | Base | Bits | Slot | Base | Bits | Slot | Base | Bits |
| ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 32 | 65,537 | 15 | 42 | 655,361 | 16 | 52 | 2,097,153 | 18 |
| 33 | 98,305 | 15 | 43 | 720,897 | 16 | 53 | 2,359,297 | 18 |
| 34 | 131,073 | 16 | 44 | 786,433 | 16 | 54 | 2,621,441 | 18 |
| 35 | 196,609 | 16 | 45 | 851,969 | 16 | 55 | 2,883,585 | 18 |
| 36 | 262,145 | 16 | 46 | 917,505 | 16 | 56 | 3,145,729 | 18 |
| 37 | 327,681 | 16 | 47 | 983,041 | 16 | 57 | 3,407,873 | 18 |
| 38 | 393,217 | 16 | 48 | 1,048,577 | 18 | 58 | 3,670,017 | 18 |
| 39 | 458,753 | 16 | 49 | 1,310,721 | 18 | 59 | 3,932,161 | 18 |
| 40 | 524,289 | 16 | 50 | 1,572,865 | 18 | | | |
| 41 | 589,825 | 16 | 51 | 1,835,009 | 18 | | | |

`distances.rar` uses the first and last distance of every slot from 10 to 59
**[RAR]**. Native archives reach 4,081,260 **[native]**.

The low four bits work as before at every width of 4 or more: read `width - 4`
high bits, then the low symbol, or reuse the remembered value for symbol 16 and
the 15 wide distances after it. Reuse carries across slots of different widths,
including the 18-bit ones **[RAR]**.

### 1.2 Length correction

For a new-distance command (main symbols 271 to 298), add to the raw length:

| Resolved distance | Add |
| --- | ---: |
| below 8,192 | 0 |
| 8,192 to 262,143 | 1 |
| 262,144 and above | 2 |

The longest match is therefore 260 bytes. There is no third step up to 4 MiB. The
second threshold is on the distance value, not the slot: 262,144 is the last
distance of slot 35 and gets 2; 262,143 in the same slot gets 1 **[RAR]**.
Archives built with 1 at 262,144, with 2 at 262,143, or with 0 at 300,000 are
rejected (`length-one-correction.rar`, `length-two-corrections-early.rar`).

Recent-distance commands never add anything, even for a 4 MiB distance. Repeating
the previous match uses its final, corrected length **[RAR]**.

### 1.3 Dictionary codes

File flag bits 5 to 7 hold the code: 0 to 6 mean 64 KiB shifted left by the code
(64 KiB to 4 MiB), and 7 marks a directory.

RAR 6.24 writes one code for all non-directory members of an archive
**[native]**:

- By default, the smallest dictionary *larger* than the biggest file, from code 1
  up to code 6. A 65,537-byte file gets code 1; a 131,072-byte file, exactly
  the size of code 1, gets code 2.
- With `-s`, never below code 4.
- Code 0 appears only when 64 KiB is asked for.
- Stored members and links carry the archive's code too. It has no effect there.

So a code of 5 on a 200-byte text file is normal. Do not allocate from the code
alone: the smaller of the code's size and the group's total unpacked size is
enough **[advice]**.

### 1.4 Window rules

- A distance equal to the dictionary size is valid. One byte more fails for codes
  2 to 5 **[RAR]** (`dictionary-256k-edge.rar`, `dictionary-256k-past-edge.rar`).
- For codes 0 and 1, RAR also accepts size + 1, and a group starting with code 0 accepts 250,000.
  Its window never seems smaller than 256 KiB **[RAR]**. RAR does not write such
  distances. Use `max(256 KiB, coded size)` to match RAR, or the coded size to be
  strict **[advice]**.
- A distance reaching before the first byte of the group yields zero bytes in RAR
  **[RAR]** (`distance-before-start.rar`). Rejecting it as corrupt is right for
  this library **[advice]**.
- Copies are byte by byte, so overlapping copies and copies that cross the
  physical end of a circular buffer need no special rule.

**Solid groups.**

- The window runs over the whole group. A dependent member may start with a copy
  from any earlier member within the window **[RAR]**
  (`solid-distance-1m.rar`). A five-member native group of 6.8 MB, larger than the
  window, decodes with a 4 MiB sliding window **[native]**.
- The *first* member of the group sets the window. With codes 0 then 6, a distance
  of 450,000 in the second member fails; with 6 then 0, or 6 then 2, it works
  **[RAR]** (`solid-first-code-small.rar`, `solid-first-code-large.rar`). Native
  groups never mix codes.
- Directories, links, stored members and empty stored members between dependent
  members change nothing, whether or not they carry the solid flag **[RAR]**
  (`solid-interleaved.rar`). A service record between them also changes nothing
  **[RAR]**.

## 2. Volume sets with mixed members

The rules here held in about 800 sets made by RAR 6.24: solid or not, stored or
compressed, plain, `-p` or `-hp`, volume sizes from 1,024 to 1,390 bytes, plus 12
sets at 6,000 bytes with directories, links and an empty directory, in both naming
schemes. RAR's test passed on each. Every member and part CRC was recomputed
**[native]**.

### 2.1 Headers per member type

Flags are shown without the dictionary code, `0x1000` (extended time) and the
common `0x8000`.

| Member | METHOD | UNP_VER | Flags | Notes |
| --- | --- | --- | --- | --- |
| Compressed | `33` (default) | 29 | split bits, `0010` if dependent | may be *larger* than the original |
| Stored | `30` | 29 | split bits | RAR picks this for some short files when neither solid nor encrypted |
| Empty file | `30` | 29 | none | PACK_SIZE 0, CRC 0 |
| Empty file, solid | `33` | 29 | `0010` | PACK_SIZE 1: only the terminal. UNP_SIZE 0 |
| Empty file, encrypted | `33` | 29 | `0404` | PACK_SIZE 16, UNP_SIZE 0 |
| Tiny file, solid | `33` | 29 | `0010` | e.g. 5 bytes stored as 55 |
| Link | `30` | 20, or 29 if encrypted | `0404` if encrypted; no solid bit | content is the target; mode 0120755 |
| Directory | `30` | 20, or 29 in an encrypted archive | code 7; also `0010` in solid archives | sizes 0, CRC 0; no encryption flag or salt even with `-p` or `-hp` |

Consequences:

- **A member with UNP_SIZE 0 can have packed data.** In a solid group it must be
  decoded like any other: its terminal sets the table state for the next member,
  and it can replace the tables.
- A directory's solid bit does not make it part of the chain.
- Encryption is per member. One set mixes encrypted files with unencrypted
  directory records.
- In solid sets the links come first, before the group's first compressed member.
  That member has the solid bit clear.
- Member order can differ from the disk order. Directories come last.

### 2.2 Split members

- Bits `0001` and `0002` work as in the existing notes, for stored and compressed
  members, solid or not, encrypted or not. A volume can hold the end of one
  member, several whole members of any type, and the start of another.
- Repeated headers agree in name, UNP_SIZE, method, version, attributes,
  dictionary code, solid bit, encryption flag and salt. Each part also repeats the
  extended time field, so later parts have the same header length.
- A nonfinal part's CRC covers its packed bytes as stored, after encryption. The
  final part's CRC covers the whole unpacked member.
- Parts can be very short; 1 byte was seen at the start and 7 at the end. An empty
  part was not seen from this producer, but the project has one from RAR 2.50.
- Encrypted parts are not multiples of 16. For example, parts of 5,915 and 3,141
  bytes make 9,056. Only the total is aligned, and the cipher chain runs through.
- After decrypting, 0 to 15 bytes follow the end of the compressed stream. Read to
  the terminal, then ignore the rest. Do not require zeros there **[advice]**.

### 2.3 Archive header and end record

| Archive | First volume | Later volumes |
| --- | --- | --- |
| New naming | `0111` | `0011` |
| Old naming (`-vn`) | `0101` | `0001` |

Add `0008` for solid, `0080` for encrypted headers, `0040` for a recovery record.
The header is always 13 bytes.

The end record is 20 bytes: flags `400F` in every nonfinal volume and `400E` in
the last. It holds the volume CRC-32, the zero-based volume index (16 bits) and
seven zero bytes. The CRC covers the volume from the marker to just before the end
record. With `-hp` it is computed over the bytes on disk, as encrypted, up to the
end record's own salt.

**A nonfinal volume can end with only complete members.** This happens when the
next header or its first bytes do not fit. The continuation flag in the end record
is then the only sign that more follows. The next volume starts with a fresh
member with no split bits. Each combination of switches produced 15 to 55 such volumes.

**Zero bytes can follow the end record** in such a volume. RAR fills the file up to
the requested volume size; 1 to 127 bytes were seen. They are outside the volume
CRC. This never happened in a volume that ends with an open part, nor in the last
volume. A reader that requires the file to end at the end record rejects these
sets. Accept a run of zeros there **[advice]**. See `zero-tail.part6.rar`
(plain) and the `zero-tail-sp` set (solid and encrypted).

### 2.4 Service records in volumes

With a comment and a recovery record (`service-X`):

- The `CMT` record sits right after the archive header of the first volume only.
- Every volume has its own `RR` record between the last file record and the end
  record. So the file record of an open part is the last *file* record, not the
  last block.
- `RR` was never split across volumes in these samples.

### 2.5 The two reference sets

| Set | Switches | Contents |
| --- | --- | --- |
| `Vn0.part01-05` | `-r -ol -v6000b` | nonsolid, plain |
| `Vsh0.part01-05` | the same with `-s -hpsecret` | solid, encrypted headers and data |

Both hold a nearly incompressible file, two texts and a smaller one split over the
volumes, an empty file, a five-byte file, two links and two directories.

## 3. Not established

- Archives from WinRAR 3.x to 5.x were not available. Default choices may differ.
- Volume sets larger than 4 GiB, and more than 65,536 volumes, were not tested.
- Whether an old-format set can have both an open part and trailing zeros is not
  known; it was not seen.
