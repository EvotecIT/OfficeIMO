# Legacy RAR (marker `52 61 72 21 1A 07 00`): names, encryption, comments, SFX and links

This supplements the project's existing envelope, version-29 LZ and volume
descriptions. It repeats their field offsets only where an example needs them.
Integers are little endian unless stated otherwise. `HEAD_*`, `PACK_SIZE`,
`NAME_SIZE` and similar capitalised names are the field names of RARLAB's
published technical note.

Every rule carries an evidence tag:

| Tag | Meaning |
| --- | --- |
| **[7zz]** | A hand-built archive that depends on the rule was listed or extracted correctly by 7-Zip (z) 26.06, or the changed variant was rejected |
| **[doc]** | Stated by RARLAB's technical note or manual |
| **[la]** | Behaviour of the libarchive RAR reader (documented facts, or observed with bsdtar 3.5.3 / libarchive 3.7.4) |
| **[pub]** | Stated by an article, paper or issue discussion |
| **[inferred]** | Follows from other rules here, or is advice. Not independently confirmed |
| **[open]** | Not established by any permitted source. Do not treat as fact |

The 7zz build used has no RAR decompressor. It confirms framing, names, stored
members and decryption. It cannot confirm any compressed member.

The archives named below were built to test one rule each. The ones kept as test
fixtures are described, with their hashes, in the
[fixture list](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/README.md).

## 0. File-header field order used below

After the 7-byte common header (checksum 2, type 1, flags 2, size 2):

| Offset | Size | Field |
| --- | --- | --- |
| 7 | 4 | PACK_SIZE |
| 11 | 4 | UNP_SIZE |
| 15 | 1 | HOST_OS: 0 MS-DOS, 1 OS/2, 2 Win32, 3 Unix, 4 Mac OS, 5 BeOS |
| 16 | 4 | FILE_CRC |
| 20 | 4 | DOS time |
| 24 | 1 | UNP_VER |
| 25 | 1 | METHOD |
| 26 | 2 | NAME_SIZE |
| 28 | 4 | ATTR |
| 32 | 8 | high packed size, high unpacked size; only with flag `0x0100` |
| next | NAME_SIZE | name field |
| next | 8 | salt; only with flag `0x0400` |
| next | variable | extended time; only with flag `0x1000` |

The order high sizes, name, salt, extended time is **[doc] [la] [7zz]**.

File-header checksum: the low 16 bits of CRC-32 from HEAD_TYPE onward. It must
include the salt and extended time when present; a checksum that stops after the
name is rejected **[7zz]**. The technical note says "through the name", which is
only accurate for headers without those later fields. The exception is a header
with an embedded old comment (section 3.2). When bytes of unknown meaning
follow the last recognised field, 7zz checks only the recognised part and
rejects a checksum over the whole header **[7zz]**, while libarchive covers the
whole header **[la]**. Suggested policy: accept either extent, nothing else
**[inferred]**.

## 1. File names

### 1.1 Which form is present

| Flag `0x0200` | Zero byte in the name field | Meaning |
| --- | --- | --- |
| clear | none | Byte name only, encoding not declared (1.4) |
| set | yes | Byte name, one zero byte, compact Unicode name **[doc] [7zz] [la]** |
| set | no | The whole field is UTF-8 **[doc] [7zz] [la]** |

NAME_SIZE counts the byte name, the separator and the compact name together
**[doc]**. The first zero byte is the separator. Later zero bytes belong to the
compact data. When both forms are present, use the Unicode one.

With the flag clear and a zero byte inside the field, 7zz ends the name at the
zero **[7zz]**. Rejecting such a header is safer **[inferred]**.

### 1.2 Compact Unicode form

The result is a sequence of 16-bit UTF-16 code units. Surrogate pairs are two
ordinary units **[7zz]**.

Layout after the separator:

1. One byte: the *shared high byte*, H.
2. Repeated groups. A group is one *control byte* followed by the operands of up
   to four operations. The control byte holds four 2-bit codes, and the most
   significant pair is used first (bits 7-6, 5-4, 3-2, 1-0).

Decoding also needs *n*, the number of units produced so far, and the byte name
B, counted from the start of the name field.

| Code | Operands | Units produced |
| --- | --- | --- |
| 0 | one byte `b` | `0x00bb` |
| 1 | one byte `b` | H as the high byte, `b` as the low byte |
| 2 | two bytes `lo`, `hi` | `hi` as the high byte, `lo` as the low byte |
| 3 | a length byte `r`, and one more byte `c` when bit 7 of `r` is set | a run of `(r AND 0x7F) + 2` units, described next |

A run copies from B at the position equal to the number of units produced so
far, so the two names stay aligned by index. For each unit:

- Bit 7 of `r` clear: the high byte is zero and the low byte is `B[n]`.
- Bit 7 of `r` set: the high byte is H and the low byte is `(B[n] + c) mod 256`.
  The carry does not reach the high byte.

then *n* increases by one. All four codes, both kinds of run, the wrap-around
and the position rule are **[7zz] [la]**.

End conditions:

- Decoding ends when the name field is used up. The unit count is not stored.
  Unused pairs in the last control byte carry no meaning **[7zz] [la]**.
- An operation whose operands are cut off produces nothing and ends decoding;
  earlier units stay **[7zz] [la]**.
- A run that would read past the end of B stops at the end of B. Nothing decoded
  after such a run was observed in either reader **[7zz] [la]**.
- The Unicode name may be shorter or longer than B **[7zz] [la]**.
- If no unit is produced, 7zz uses the byte name; libarchive reports an unusable
  name **[7zz] [la]**.

A strict reader may treat cut-off operands and runs past B as corrupt. No
evidence was found that a producer writes them **[inferred]**.

Size bound: every unit from codes 0 to 2 costs at least one byte, and each run
is limited by the length of B. The unit count never exceeds NAME_SIZE
**[inferred]**.

### 1.3 Worked examples

All are members of `names-unicode.rar`, flag `0x0200` **[7zz]**. `|` marks the
separator.

| Name field (hex) | Result |
| --- | --- |
| `61 62 63 2E 74 78 74 \| 00 00 61 62 63 2E 00 74 78 74` | `abc.txt` |
| `5F 5F 2E 74 78 74 \| 04 50 3F 40 2E 74 00 78 74` | `пр.txt` |
| `5F 5F 5F 5F \| 00 AA 42 01 2D 4E 3D D8 00 DE` | `ł中😀` |
| `5F 61 62 63 2E 74 78 74 \| 01 70 7C 05` | `żabc.txt` |
| `30 31 32 33 34 35 36 37 38 39 \| 04 C0 88 10` | `рстуфхцчшщ` |
| `F0 F1 F2 \| 04 C0 81 20` | `АБВ` |
| `41 42 43 44 45 46 47 48 \| 01 7B 01 00 01 4E 01` | `āBC丁EFG` |
| `64 69 72 5C 5F 5F \| 01 D4 02 7C 07` | `dir\żć`, shown as `dir/żć` |
| `C5 BC C3 B3 C5 82 C4 87 2D E6 97 A5 E6 9C AC F0 9F 98 80 2E 74 78 74` | `żółć-日本😀.txt` (UTF-8 form) |

The second row: H = `04`; control `50` = pairs 1,1,0,0; `3F` and `40` with H give
U+043F and U+0440; `2E 74` give `.t`; control `00`; `78 74` give `xt`.

The seventh row: H = `01`; control `7B` = pairs 1,3,2,3. Code 1 with `01` gives
U+0101 and n = 1. A run with `r = 00` has two units, `B[1]` and `B[2]`: `BC`,
n = 3. Code 2 with `01 4E` gives U+4E01, n = 4. A run with `r = 01` has three
units from `B[4]`: `EFG`.

The fifth row: `r = 88` means ten units with an adjustment of `10`; `30 + 10 =
40` with H = `04` gives U+0440, and so on. In the sixth row, `F0 + 20` wraps to
`10`, giving U+0410 rather than U+0510.

### 1.4 Byte names without a Unicode form

The format has no code-page field **[doc]**, by omission. HOST_OS is the only
hint.

- 7zz decodes valid UTF-8 bytes as UTF-8 even with the flag clear
  (`names-utf8-without-flag.rar`). It shows other high bytes as placeholder
  characters, the same for every HOST_OS value 0 to 6 **[7zz]**.
- libarchive uses the current locale's default character set unless the caller
  overrides it **[la]**.
- Names from DOS, OS/2 and Windows producers are in some 8-bit or double-byte
  code page of the creating machine. Names from Unix producers are in the
  creating process's locale encoding. Public reports only establish that names
  are unreadable without the original code page **[pub]**. Whether a particular
  Windows producer wrote the OEM or the ANSI code page is **[open]**.

Suggested policy **[inferred]**: ASCII as is; otherwise strict UTF-8 if every
byte sequence is valid; otherwise a caller-selected code page; otherwise a
lossless escaped form with a diagnostic. For HOST_OS 0, 1 and 2, an OEM page is a
reasonable first suggestion to the user, not a safe silent default.
`names-codepage-bytes.rar` holds `BE A2 88 2E 74 78 74`, which is `żół.txt` in
code page 852.

Even when a Unicode name exists, keep the raw byte name for diagnostics.

### 1.5 Path separator

- Producers write a backslash (`5C`), including on Unix (project evidence).
  7zz and libarchive turn it into a slash for every HOST_OS tested, in byte names
  and in decoded names **[7zz] [la]**.
- A slash is also accepted as a separator **[7zz]**. Treat both as separators
  *after* decoding, then apply the normal unsafe-path checks. Decoding can
  produce separators, dots, colons and U+0000 that are absent from the byte name,
  so checks on the byte name are not enough **[inferred]**. 7zz cut a decoded
  name at U+0000 **[7zz]**; reject it instead.
- A lone surrogate can be encoded. 7zz shows U+FFFD **[7zz]**. Decide explicitly
  between rejection and replacement.
- File flag `0x0800` marks an old version of a file and the name ends in `;n`
  **[doc]**. 7zz leaves the suffix in place **[7zz]**.

## 2. Encryption

### 2.1 Flags

| Where | Bit | Meaning |
| --- | --- | --- |
| Archive header | `0x0080` | Every block after the archive header has an encrypted header **[doc] [7zz]** |
| Archive header | `0x0200` | An encryption-version byte follows the two reserved fields **[la]**; see 2.7 |
| File header | `0x0004` | This member's packed data is encrypted **[doc] [7zz]** |
| File header | `0x0400` | An 8-byte salt follows the name **[doc] [7zz]** |

The two kinds are independent in the framing. An archive with encrypted headers
can hold a member whose data is not encrypted **[7zz]**
(`hp-header-48-bytes.rar`). Members with different salts, and unencrypted
members, can be mixed (`enc-mixed.rar`) **[7zz]**. A salt on a member without the
encryption flag is ignored **[7zz]**.

### 2.2 Cipher by UNP_VER

| UNP_VER | Cipher | Status |
| --- | --- | --- |
| 15 | RAR 1.5 proprietary cipher | Out of scope |
| 20, 26 | RAR 2.0 proprietary cipher | Out of scope |
| 29, 36 | AES-128 in CBC mode | This section |

RARLAB published no description of the first two **[pub]**. They are commonly
called the "RAR 1.5" and "RAR 2.0" encryption. They are not AES and need a clear
"unsupported encryption" result.

Data encrypted by the rules below was read correctly with UNP_VER 29, 30, 35,
36, 37 and 40, and not with 15, 20, 26 or 28 **[7zz]**. So the test in 7zz is
"29 or more". Limit support to 29 and 36 unless there is a reason for more
**[inferred]**. The version field selects the cipher for stored members too, so a
stored encrypted member with UNP_VER 20 is not AES **[7zz]**.

### 2.3 Password

- Encoded as UTF-16 little endian, without a byte-order mark or terminator.
  Characters outside the basic plane use surrogate pairs **[7zz] [pub]**
  (`enc-password-unicode.rar`). No normalisation or case change was seen; a
  password is case-sensitive **[doc]**.
- 7zz uses at most the first 127 UTF-16 units and ignores the rest **[7zz]**.
  Whether RARLAB's own tools cut at the same point is **[open]**. Cutting there is
  the compatible choice; report it when it happens.
- Long passwords need section 2.5.

### 2.4 Key and IV

Let R be the encoded password followed by the 8 salt bytes. Without a salt, R is
the password alone **[7zz]** (`enc-no-salt.rar`). Let L be its length in bytes.

One SHA-1 computation runs over a long message made of 262,144 (2^18) rounds.
Round *i*, from 0, contributes:

1. the bytes of R
2. three bytes holding *i*, least significant byte first

IV: in rounds 0, 16384, 32768, and so on up to 245760 (16 rounds in all),
*after* both parts of that round were added, take the SHA-1 digest the message
would have if it ended there. The last digest byte (the twentieth) becomes the
next IV byte. Round 0 gives IV byte 0. Taking this digest must not disturb the
running computation.

Key: after the last round, take the SHA-1 digest of the whole message. Use its
first 16 bytes. Reverse the byte order inside each group of four bytes. The other
four digest bytes are unused.

The AES key is those 16 bytes in ordinary AES byte order. Mode is CBC. All of
this is **[7zz]**; 2^18 rounds, UTF-16LE, SHA-1, the 8-byte salt, AES-128-CBC and
the 0x4000 interval are also **[pub]**. One public article describes the mode as
ECB. That is wrong: only CBC with the derived IV produced readable archives
**[7zz]**.

Example, password `secret`, salt `11 12 13 14 15 16 17 18`:

```text
R (L = 20)            73006500630072006500740011121314 15161718
message, round 0      R 00 00 00
message, round 1      R 01 00 00
digest after round 0  bc34c85215db595deb2856d4f3185ec8b9b013c2   -> IV[0] = c2
digest after round 1  09a83188fe13c0ab33421a81a54b4388bf26c199   (not sampled)
final digest          63eec3d4 bb4c6ee3 e1c555d2 b4e71af1 466fb230
key                   d4c3ee63 e36e4cbb d255c5e1 f11ae7b4
IV                    c2c54676ff1cb0b62c2a7f8f79016fc9
```

More vectors, computed for the witnesses. Rows marked with a file are
**[7zz]** through that file:

| Password | Salt | Key | IV | File |
| --- | --- | --- | --- | --- |
| `secret` | none | `5ed5386d4f34a94c10b0e46a4b9be66e` | `c1650ef375d38658e713dc1f71ebc42f` | `enc-no-salt.rar` |
| `secret` | `a1a2a3a4a5a6a7a8` | `8fe1e0a303effc5999b130a3e09d2cc1` | `91749fc742924a2686681d57d7900da8` | `hp-stored.rar` |
| `secret` | `3132333435363738` | `decea212b44cb767bbc566ef859fafdc` | `d6bd6c4d35fa40d89b38a22ff61ff1a1` | `hp-stored.rar` |
| `zażółć😀` | `1112131415161718` | `77671c7d53d932303726af4699aa103b` | `9007bfc033f2728b44da4d0efdbbe0ce` | `enc-password-unicode.rar` |
| `abcdefghijklmnopqrstuvwxyz01` (28) | same | `3b58c8d9e573fa7d11ecf2c6d3b4d87a` | `d4262e0cce4d73ec188572ef55ee3a4e` | `enc-password-28.rar` |
| `abcdefghijklmnopqrstuvwxyz012` (29) | same | `51ab6a8d7e64b9f91ee87d96a98617f2` | `ca4d1b177ab6dd0621ec7366e4585fea` | `enc-password-29.rar` |

The manifest adds 60- and 127-character passwords.

### 2.5 Long passwords: R changes during the derivation

Standard SHA-1 over the message above gives the wrong key when L is 65 or more.
With a salt that means 29 or more UTF-16 units; without one, 33 or more. Tests:
28 units work with standard SHA-1; 29, 32, 60, 61, 64, 92, 93 and 127 units do
not, and do work with the rule below **[7zz]**. A public hashcat issue reports
the same 28/29 threshold **[pub]**.

SHA-1 consumes the message in 64-byte blocks. The rule: when a block is taken
wholly from inside one round's R, and it is not the block that the start of that
R completes or begins, the 64 bytes of R it came from are overwritten after the
block is hashed. The changed R is what all later rounds feed.

Precisely, at the start of a round let j be the number of message bytes so far,
modulo 64.

1. The first 64 - j bytes of R complete the pending block. When j is zero, this is
   a full block made of the first 64 bytes of R. This block is hashed and never
   causes a change.
2. From offset p = 64 - j in R, while p + 64 is at most L: hash the 64 bytes at p
   as a normal SHA-1 block, using their current values. Then replace those 64
   bytes with the last sixteen words of that block's SHA-1 message schedule
   (the expanded words numbered 64 to 79 of 0 to 79), in order, each written
   **least significant byte first**. Then add 64 to p.
3. The remaining bytes of R stay pending. The three counter bytes follow and never
   cause a change.

The hash state itself is always standard SHA-1 of the bytes that were fed. Only
the source bytes for later rounds change. Salt bytes at the end of R change in the
same way as password bytes. IV sampling and finalisation do not change R. Writing
the words most significant byte first fails in 7zz at every long length tested
**[7zz]**.

Worked example, 29-character password `abcdefghijklmnopqrstuvwxyz012` with salt
`11..18`, so L = 66 and each round adds 69 bytes:

- Rounds 0 to 37 change nothing. For step 2 to apply, j must be 62 or 63.
- Round 38 starts with j = 62. The first 2 bytes of R complete a block. The 64
  bytes at offset 2 are then hashed as one block, whose schedule words 64 and 79
  are `3D9B6324` and `A7D4783B`, and are overwritten.
- Round 51 starts with j = 63 and overwrites offsets 1 to 64. Its words 64 and 79
  are `C9C23227` and `56E95013`.

```text
R before round 38
6100620063006400650066006700680069006a006b006c006d006e006f007000
7100720073007400750076007700780079007a00300031003200111213141516
1718
R after round 38
610024639b3da42496b83fefedb5f5e5fa849c17d92d1b1c3d7307925b616b1d
21ff2b506ff8440f29eedc67012297b1b2d22f2df3ef9012cb36356d80643b78
d4a7
R after round 51
612732c2c9dc97333f1fcab3b9f4e7a1e9b2a05f26f2f495d29fd3162c4878ba
b290c7d209688d9c0f657c5977d0fc942e3f31df22eb518231af636d1f1350e9
56a7
```

R differs per member once it has changed, so start each derivation from a fresh
R. Results depend only on password and salt; cache them per salt.

### 2.6 Encrypted member data

- The packed stream is compressed first (or stored), padded to a multiple of 16
  bytes, then encrypted as one CBC sequence from the derived IV. PACK_SIZE is the
  padded length **[7zz]**, stored members.
- UNP_SIZE and FILE_CRC describe the plain, unpacked content. The CRC is an
  ordinary CRC-32 with no key mixed in **[7zz]**.
- Padding content is not checked: zeros, `EE` bytes and a whole extra block were
  all accepted **[7zz]**. For a stored member, take the first UNP_SIZE bytes. For
  a compressed member, up to 15 bytes of padding follow the real end of the
  stream, so a rule that demands zero padding or an exact packed end must be
  relaxed for encrypted members **[inferred]**.
- A packed length that is not a multiple of 16 is an error **[7zz]**
  (`bad-packed-not-multiple-of-16.rar`).
- An empty member may carry the encryption flag with no data **[7zz]**.

**Solid archives.** Each member is its own CBC sequence, starting again from the
IV of its own salt. Salts may be equal or different. Confirmed for stored members
with solid flags **[7zz]** (`enc-solid-flags-stored.rar`). For compressed solid
members, decrypt each member separately, then feed the plain packed streams to
the decompressor as in an unencrypted solid group. The dictionary carries over;
the cipher state does not **[inferred]**. `enc-compressed-v29.rar` and
`enc-compressed-solid-v29.rar` follow this rule using genuine packed streams, but
no independent reader confirmed them.

**Split members.** The parts' packed bytes, joined in volume order, form one CBC
sequence. The chain does not restart in the next volume, and restarting it fails.
A volume can end in the middle of a cipher block; carry the odd bytes over
**[7zz]** (`enc-split.part1.rar` cuts at byte 501). Only the total must be a
multiple of 16. Each part's header repeats the salt. When a later part carried a
different salt, 7zz ignored it and used the first part's **[7zz]**; rejecting the
mismatch is safer **[inferred]**.

In a non-final part, FILE_CRC is the CRC-32 of that part's *encrypted* bytes, so
it can be checked without the password. A CRC over the plain bytes is rejected
**[7zz]**. The final part holds the CRC of the whole plain content.

### 2.7 Encrypted headers

The marker and the archive header stay readable. Flag `0x0080` in the archive
header applies to every following block, including service and end blocks. Each
is stored as:

| Part | Size |
| --- | --- |
| salt for this header | 8 bytes, not encrypted |
| encrypted header | HEAD_SIZE rounded up to a multiple of 16 |
| data area, for blocks that have one | PACK_SIZE or ADD_SIZE, starting right after the padded header |

- Key and IV come from the same password and this header's salt, by sections 2.4
  and 2.5. Every header starts a new CBC sequence **[7zz]**.
- HEAD_SIZE holds the real length without salt or padding, and the header
  checksum covers only the real header **[7zz]**.
- A header whose length is already a multiple of 16 has no padding. An added
  block of padding breaks the archive **[7zz]** (`hp-header-48-bytes.rar`).
- Padding content is not checked **[7zz]**.
- Salts of different headers may be equal or different **[7zz]**. One article
  says producers reuse a salt across an archive **[pub]**, so caching by salt
  removes most of the cost.
- The data area is not covered by header encryption. A member's data has its own
  encryption flag and the salt in its (decrypted) header **[7zz]**.

To read one: take 8 salt bytes, decrypt the first 16-byte block, read HEAD_SIZE
from its bytes 5 and 6, check that it is at least 7 and that the rounded length
fits in the input, then decrypt the rest and check the checksum. Every field is
untrusted until the checksum passes.

An encrypted end block is 24 bytes: 8 of salt and 16 of cipher text **[7zz]**.
In each volume of a split archive, headers are encrypted separately and member
data still continues across volumes **[7zz]** (`hp-split.part1.rar`).

7zz reported an error for an encrypted-header archive that simply stopped after
the last member without an end block, although it accepts the same omission in a
plain archive **[7zz]**.

The encryption-version byte (archive flag `0x0200`): libarchive describes one
extra byte after the reserved fields, making the header at least 14 bytes, and
includes it in the checksum **[la]**. 7zz accepted such a header only when the
checksum covered the first 13 bytes, and also accepted the flag with a 13-byte
header **[7zz]**. The byte's values, and whether any producer writes it, are
**[open]**. Accept both checksum extents, do not require the byte, and do not use
its value to choose a cipher **[inferred]**.

Worked example, `hp-stored.rar`, password `secret`:

```text
marker              52 61 72 21 1A 07 00
archive header      CE 99 73 80 00 0D 00 00 00 00 00 00 00
header salt         A1 A2 A3 A4 A5 A6 A7 A8
encrypted header    6A 30 2B BC 74 12 AC 9D 3A D1 B6 88 0D 08 58 F7
(64 bytes)          37 7C 3B C3 E8 71 40 6C 60 17 24 2E D2 0B F4 5A
                    B0 B9 55 34 6B 26 FF 85 A2 95 19 BC F2 04 78 F3
                    F5 65 20 4D 33 88 DA B7 C1 41 0F 0C 55 1E 3B 72
decrypts to         AC D0 74 04 84 31 00 30 00 00 00 26 00 00 00 03
(49 bytes and       A5 70 7F 03 00 60 21 5D 1D 30 09 00 A4 81 00 00
 15 zero bytes)     68 65 6C 6C 6F 2E 74 78 74 11 12 13 14 15 16 17
                    18 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00
member data         1C 45 33 20 46 C9 31 65 73 9D F6 93 A9 D6 FD 6D
(48 bytes)          2F 64 C0 0D 90 7B 7F 0B 3B 95 E8 2F DD 37 D7 19
                    4F B5 DB D3 FF 39 E0 1C 7D 1F 31 BD 04 D1 82 B6
decrypts to         "Hello from an encrypted RAR 4 member." 0A, then 10 zero bytes
end-block salt      31 32 33 34 35 36 37 38
encrypted end block 83 76 A7 1D 51 BC 91 33 73 7F 4A DE C6 33 EB 7C
decrypts to         C4 3D 7B 00 40 07 00, then 9 zero bytes
```

In the member header, flags are `0x8404`, HEAD_SIZE is `0x31` (49), PACK_SIZE is
`0x30` (48), UNP_SIZE is `0x26` (38), UNP_VER is `0x1D` (29), METHOD is `0x30` and
the salt is `11..18`. The member data therefore uses the first key in 2.4.

### 2.8 Wrong passwords

There is no password check value anywhere in this format **[pub]**.

| Case | What the reader sees |
| --- | --- |
| Encrypted headers | The first decrypted header has an impossible size or a failing 16-bit checksum. 7zz reports "Cannot open encrypted archive. Wrong password?" **[7zz]** |
| Stored member | Full-length output with a CRC-32 mismatch **[7zz]** |
| Compressed member | Usually an invalid stream early on, otherwise a CRC-32 mismatch **[pub]**; not testable with this 7zz |

A wrong password and damaged data look the same: corrupting an encrypted header
gives the same message **[7zz]**. The error should say "wrong password or damaged
data". The header checksum has 16 bits, so about one wrong password in 65,536
passes it for one header; also check the type, size and field bounds, and do not
report a password as correct on that basis alone **[inferred]**. Never release a
member's content before its CRC-32 matches. A compressed bomb or a huge claimed
size can come from random decrypted bytes, so the normal limits must apply before
allocation **[inferred]**.

## 3. Comments and service records

### 3.1 Service block (type `0x7A`), RAR 3.x and 4.x

The technical note names type `0x7A` as "subblock" and says RAR 3.x keeps
comments in a separate block and does not set archive flag `0x0002` or file flag
`0x0008` **[doc]**. It publishes no body layout.

The block has the same layout as a file header (section 0), followed by PACK_SIZE
data bytes **[la] [7zz]** for framing. The name field holds a short ASCII service
name instead of a path. RARLAB documents these names for RAR 5 **[doc]**:

| Name | Content |
| --- | --- |
| `CMT` | archive comment |
| `ACL` | NTFS permissions |
| `STM` | NTFS alternate data stream |
| `RR` | recovery record |

The use of the same names in legacy archives is an inference from that list
**[inferred]**, as are further names for owner, authenticity and extended
attributes, whose spelling is **[open]**. Do not depend on a closed list.

Skipping any `0x7A` block with any name, before, between or after members, works
and does not produce a member **[7zz]** (`services.rar`). Rules for safe skipping:

- Check the header checksum and extents as for a file header, then skip
  HEAD_SIZE + PACK_SIZE. With flag `0x0100`, include the high size half.
- Never show a service block as a file, never write it to disk, and never let its
  name take part in name-collision checks.
- `ACL`, `STM` and owner records concern the member before them **[inferred]**.
  Losing them loses metadata, so a diagnostic is useful.
- A service block can have flag bits for solid, split or encryption with the same
  positions as file flags **[inferred]**. Skipping is by size, so they do not
  matter unless the content is read.

**Reading `CMT`.** Take METHOD, UNP_VER, UNP_SIZE and FILE_CRC as for a member
**[inferred]** from the shared layout. METHOD `0x30` means the data is the text.
Other methods mean a normal compressed stream of that version, decoded with fresh
state. With flag `0x0004`, decrypt first as in 2.6.

What is not established **[open]**: which field says that the text is 16-bit
Unicode rather than a byte encoding, and which code page a byte comment uses.
None of the permitted sources gives it and 7zz does not display these comments. Do
not guess silently. Options until a genuine specimen is examined:

- Show the comment only when it decodes strictly as ASCII or UTF-8, or as UTF-16LE
  with an even length and plausible text. Otherwise report "comment present,
  encoding not determined" and give access to the raw bytes.
- Resolve it by comparing two comments made by a RARLAB 3.x to 6.x command-line
  tool writing this format, one ASCII and one with non-Latin text, and looking at
  which header field differs.

The manuals give the largest comment as 62,000 bytes in older versions and 256 KB
in later ones **[doc]**. Cap UNP_SIZE at 256 KiB, or twice that if it might be
16-bit text **[inferred]**.

### 3.2 Old embedded comment (type `0x75`), RAR 1.5 to 2.x

The comment block sits *inside* the archive header or a file header and is
counted in that header's HEAD_SIZE. It does not exist on its own **[doc]**. It is
announced by archive flag `0x0002` or file flag `0x0008`.

| Offset | Size | Field **[doc]** |
| --- | --- | --- |
| 0 | 2 | checksum over type through COMM_CRC (offsets 2 to 12) |
| 2 | 1 | `0x75` |
| 3 | 2 | flags |
| 5 | 2 | size: 13 plus the stored comment length |
| 7 | 2 | unpacked comment length |
| 9 | 1 | version needed to unpack |
| 10 | 1 | method, `0x30` to `0x35` |
| 11 | 2 | low 16 bits of the CRC-32 of the unpacked comment |
| 13 | rest | comment data |

- In an archive header the block starts at offset 13, after the reserved fields.
  In a file header it starts after the name **[doc]**, and after any later
  optional field **[inferred]**.
- The outer header's checksum does not cover the comment block. For the archive
  header it covers offsets 2 to 12; for the file header, type through name
  **[doc] [7zz]**. A checksum over the whole header is rejected **[7zz]**.
- libarchive covers the whole archive header instead **[la]**, so it may refuse
  genuine archives with old comments.
- Method `0x30` is plain bytes in the creating system's code page; treat them as in
  1.4 **[inferred]**. Compressed comments of this age use the version 15 or 20
  algorithms, which this project does not decode. Report "comment present, not
  readable".
- 7zz reports "Comment" as a characteristic of the archive when the flag is set
  but never shows the text **[7zz]**. So the comment checksum and the text are
  **[doc]** only.
- HEAD_SIZE is 16 bits, so an embedded comment cannot exceed about 64 KiB.

Example, start of an archive with the text `Archive comment text`, `0D 0A`,
`second line` (33 bytes):

```text
52 61 72 21 1A 07 00
08 1A 73 02 00 3B 00 00 00 00 00 00 00         archive header, size 0x3B, checksum over 11 bytes
91 65 75 00 00 2E 00 21 00 0F 30 4E 98         comment header: size 0x2E, length 0x21, version 15, stored
41 72 63 68 69 76 65 20 ...                    33 comment bytes
```

### 3.3 Other old blocks

| Type | Content **[doc]** | Handling |
| --- | --- | --- |
| `0x76` | authenticity information | common header, then opaque bytes |
| `0x77` | old subblock: data size 4, subtype 2, reserved 1 (zero), then subtype fields | skip HEAD_SIZE + data size; subtype `0x0100` is OS/2 extended attributes |
| `0x78` | old recovery record | skip |
| `0x79` | authenticity information | skip |
| `0x7B` | end of archive (project evidence) | stop |

General rule **[doc] [7zz]**: total length is HEAD_SIZE, plus the 4-byte value at
offset 7 when flag `0x8000` is set. Types `0x75` to `0x7A` are skipped this way
(`old-blocks.rar`). Flag `0x4000` only matters to programs that update archives.

- 7zz does not verify the checksum of a skipped old block **[7zz]**; libarchive
  does, over the header and the added data for some types **[la]**. The coverage
  for `0x76` to `0x79` is not published **[open]**, so a mismatch there should be
  at most a warning **[inferred]**.
- 7zz stops with a header error on unknown types (`0x60` and `0x7C` tested)
  **[7zz]**. The technical note would allow skipping them **[doc]**. Stopping with
  a clear error is the conservative choice.
- Authenticity data is not proof of anything to this library. Never report it as
  verified.

## 4. Self-extracting files

- A self-extracting archive is an executable module followed by an ordinary
  archive starting with the marker. The module does not contain the marker
  sequence **[doc]**, but do not rely on that for hostile input.
- RARLAB's current note says anything before the signature counts as the module, and
  that RAR assumes at most 1 MB for it, which may grow **[doc]**. The older note
  gives no limit **[doc]**.
- The marker can be at any byte offset. 7zz found it at 2, 3, 100, 513, 65,536,
  1,048,583 and 4,194,307 **[7zz]**. libarchive looks only in files starting with
  `MZ` or the ELF signature, only at multiples of 16, and only within the first
  512 KiB **[la]**. Real modules are usually aligned, but a byte-wise search is
  the compatible one.
- Archive offsets need no adjustment beyond a fixed base. Block sizes are
  relative, so walking starts at the marker. When absolute positions are reported
  or a whole-volume CRC from the end block is checked, count from the marker, not
  from the start of the file **[inferred]** for the CRC, **[7zz]** for walking.
- Later volumes of a self-extracting set are ordinary volumes with the marker at
  offset zero **[7zz]** (`sfx-split.part1.exe`). The base offset belongs to the
  first volume only.
- Encrypted headers work the same way after a module **[7zz]** (`sfx-hp.exe`).

Rejecting false positives. At each candidate:

1. All seven marker bytes match. Six matching bytes followed by `01 00` are the
   RAR 5 signature and belong to the other reader **[doc]**. The two forms differ
   at the seventh byte, so a scan can look for both.
2. The next block has type `0x73`, a HEAD_SIZE of at least 13 that fits, and a
   correct header checksum. 7zz continues searching when the marker stands alone,
   or when the archive header's checksum is wrong **[7zz]** (`sfx-decoys.exe`).
3. Optionally, for archives without encrypted headers, check that the following
   block also has a valid type, size and checksum. 7zz does not: a complete false
   marker *and* valid archive header stopped it from finding the real archive
   **[7zz]**. An implementation that continues past such a decoy is more tolerant,
   but two readers may then disagree about the content, so report the prefix size.

Suggested limit: 1 MiB by default, configurable **[inferred]**. Scan forward once
with six bytes of overlap between buffers. Require an executable signature (`MZ`,
ELF, Mach-O or `#!`) if searching arbitrary input would be surprising. 7zz
searches files without one **[7zz]**. Read the module as opaque bytes and never
run it.

Data after the end block is not part of the archive. 7zz lists it as a tail and
succeeds **[7zz]** (`tail-after-end.rar`). A signature appended to an SFX file is
an ordinary example.

## 5. Symbolic links from Unix hosts

- HOST_OS is 3 and ATTR holds the Unix mode. The file-type bits (`mode AND
  0170000`) equal `0120000` for a symbolic link, for example ATTR `FF A1 00 00`
  for mode 0120777. There is no separate link flag or record **[7zz] [la]**.
- The target is the member's *content*. UNP_SIZE is its length in bytes, FILE_CRC
  its CRC-32, and there is no terminator **[7zz] [la]** (`symlinks.rar`).
- It is packed like a file. Stored is what the witnesses use. Handle a compressed
  or encrypted target through the normal member path: an encrypted target is
  **[7zz]**, a compressed one **[inferred]**. libarchive reads the packed bytes
  directly as the target **[la]**, which is only right for stored links.
- The target's encoding is not declared. Treat it as in 1.4, normally UTF-8. A
  backslash is a normal character in a target and must not become a slash. 7zz
  created a link to `d\x` unchanged **[7zz]**.
- Targets may be absolute, contain `..`, or be empty. 7zz refused `../outside`
  when extracting **[7zz]**. Apply the library's normal link policy.
- Limit the target length before reading it. libarchive uses 1 MiB **[la]**; a
  few KiB covers real paths **[inferred]**.
- For HOST_OS 4 and 5, libarchive also reads ATTR as a Unix mode **[la]**. 7zz did
  not report a link for HOST_OS 4 **[7zz]**. For HOST_OS 0 to 2, ATTR holds DOS
  attributes, and the `0170000` test must not be applied.
- Hard links and other special files have no documented form here. Device, FIFO
  and socket mode bits can appear in ATTR; treat them as unsupported
  **[inferred]**.

## 6. Limits and malformed input

| Input | Observed in 7zz | Recommendation |
| --- | --- | --- |
| HEAD_SIZE below 7 (including 0) | header error | reject; it would loop forever |
| Archive header shorter than 13 | not tested; libarchive rejects | reject |
| Extra bytes in the archive header, no known flag, checksum over all of it | not opened | accept only by an explicit rule |
| NAME_SIZE larger than the header | lists nothing, no error | reject with a clear error |
| Salt flag with fewer than 8 bytes left | lists nothing, no error | reject |
| Empty name | uses the archive's own name | reject |
| Data length not a multiple of 16 with AES | data error | reject before deriving a key |
| End block missing, plain headers | accepted | keep the project's present rule |
| End block missing, encrypted headers | error | report as truncated |

The first column's behaviours are **[7zz]** except where noted; the last column
is **[inferred]**.

Cost: one derivation hashes 262,144 x (L + 3) bytes, about 6 MB for a short
password and 69 MB for 127 characters. A hostile archive can use a new salt for
every header and member, so charge each derivation to the operation budget, cache
by salt with a bounded cache, and check cancellation inside the loop
**[inferred]**.

Order of checks that avoids needless work: sizes and extents, then packed-length
alignment, then split-part CRC (possible without a password), then key
derivation, then content.

## 7. What is still open

1. How a legacy `CMT` record marks Unicode text, and its byte code page (3.1).
2. Compressed plus encrypted members, including solid ones, have no independent
   confirmation (2.6). The two witnesses are built from the rule being described.
3. Names and body layouts of legacy owner, authenticity, stream and permission
   records (3.1), and checksum coverage of the old block types (3.3).
4. Whether producers write the archive encryption-version byte (2.7).
5. OEM or ANSI bytes in names from old Windows versions (1.4).
6. All encryption witnesses are hand-built. No archive encrypted by a RARLAB tool
   was available. One made with `-p`, one with `-hp`, one solid and one split,
   plus commented archives, would settle items 1, 2 and 4 at once.
7. The 127-unit password limit and the long-password rule are confirmed in 7zz,
   not in a RARLAB tool.

## 8. Kinds of source

| Subject | RARLAB text | Independent reader (libarchive) | Article, paper, issue | 7zz test |
| --- | --- | --- | --- | --- |
| Name flag, separator, UTF-8 form | yes | yes | - | yes |
| Compact name operations | - | yes | - | yes |
| Encryption flags, salt position | yes | yes | yes | yes |
| Rounds, hash, UTF-16LE, CBC | - | - | yes | yes |
| Feed order, counter form, sampled byte, key byte order | - | - | partly | yes |
| Long-password rule | - | - | threshold only | yes |
| Header salts, alignment, split and solid cipher state | - | - | - | yes, stored data |
| Service block framing | type only | yes | - | yes |
| Old comment layout | yes | - | - | framing only |
| SFX | yes | yes | - | yes |
| Symbolic links | - | yes | - | yes |
