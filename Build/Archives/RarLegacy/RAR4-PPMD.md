# PPMd blocks in legacy RAR

These notes describe the PPMd blocks of version-29 members (RAR 2.9 to 4). They add to the
[general LZ description](GeneralLz/V29-GENERAL-LZ-WIRE.md) and the [filter notes](RAR4-FILTERS.md).

Each statement carries its evidence:

- **[RAR]**: seen in an archive that RAR made; the member decodes to its CRC-32.
- **[constructed]**: used in a constructed archive that 7-Zip 26.01 and SharpCompress 0.50.12
  decode to the same bytes.

The model is PPMd variant H, the same one 7z uses, but its bytes come from the carryless
range coder of ZIP method 98. No source code of RAR or UnRAR was used.

## 1. Block header

A block starts on a byte boundary. Bits are read from the high end of each byte.

| Field | Size | Meaning |
| --- | --- | --- |
| Block type | 1 bit | 1 for PPMd **[RAR]** |
| New model | 1 bit | Start a new model; otherwise go on with the last one **[RAR]** |
| Escape given | 1 bit | An escape byte follows **[RAR]** |
| Order code | 5 bits | Used only with a new model |
| Memory | 1 byte, with a new model | Model memory in MiB, minus one **[RAR]** |
| Escape byte | 1 byte, if given | Replaces the escape byte **[RAR]** |
| Range coder | 4 bytes | Its first four bytes, high byte first **[RAR]** |

- The order is the code plus one up to 16. Above that it is 16 + 3 × (code − 15), so 64 at most.
  A new model with order 1 is invalid. The larger steps are **[constructed]**.
- The escape byte is 2 at the start of an independent member **[RAR]**. A given one stays in force
  for later blocks, also in later members of a solid group **[RAR]**.
- The range coder starts afresh with each block, even when the model goes on **[RAR]**.

## 2. Content

Every decoded byte other than the escape byte is content. After an escape byte, the next decoded
byte is a code:

| Code | Then | Meaning |
| --- | --- | --- |
| 0 | nothing | The block ends and a block header follows **[RAR]** |
| 2 | nothing | The member ends **[RAR]** |
| 3 | a filter command | Same bytes as in an LZ block, see the [filter notes](RAR4-FILTERS.md) **[constructed]** |
| 4 | 4 bytes | A match: distance in three bytes, high byte first, plus 2; then the length, plus 32 **[RAR]** |
| 5 | 1 byte | A repeat of the last byte: length plus 4 **[RAR]** |
| other | nothing | The escape byte itself as content **[RAR]** |

Codes and the bytes after them are decoded with the same model as content, and train it.

## 3. What carries over

- LZ and PPMd blocks share one window, so a match can reach data from either **[RAR]**.
- After code 0 the next header starts right after the last byte the range coder took
  **[RAR]**. The coder never reads ahead.
- PPMd blocks leave the last LZ table alone. An LZ block after PPMd that asks to keep a table when there
  was none yet counts its code lengths from zero **[constructed]**.
- The next member of a solid group starts with a block header. It can go on with the model
  **[RAR]**.
- RAR writes eight more bytes, `00 bf 88 67 f6 a9 ff d4`, after code 2 in every sample. They have no
  known meaning, and no reader needs them.
- Encryption and volumes work on the packed bytes as for LZ **[constructed]**; volumes also **[RAR]**.

## 4. Archives used

The repository holds `literal-v29/forced-ppm.rar`, made with RAR 6.24, and the constructed
archives in `ppmd/`. These public test files were also read, and are not copied here:

| File | Source | SHA-256 | Covers |
| --- | --- | --- | --- |
| `test_read_format_rar_compress_best.rar` | libarchive 3.8.4 | `7005b3c6…fe0e06` | Default PPMd use |
| `test_read_format_rar_ppmd_lzss_conversion.rar` | libarchive 3.8.4 | `1c75b4b3…606183` | 241,647,978 bytes that change between PPMd and LZ blocks |
| `test_read_format_rar_multivolume.part0001.rar` to `part0004.rar` | libarchive 3.8.4 | `6c4d7f55…508c63` (first part) | PPMd members split over volumes |
| `Rar4.mixed.ppm_solid.rar` | SharpCompress `305901c7` | `41b3f54f…dad41a` | Solid group, continued models, LZ blocks, an escape byte that stays in force |

Every member matched its CRC-32, and the first two and the last were also compared with the
output of 7-Zip 26.01.

## 5. Not established

- No archive made by RAR with a filter command inside a PPMd block, or with encrypted PPMd members, was
  available. Those two rest on constructed archives.
- The meaning of the eight trailing bytes.
