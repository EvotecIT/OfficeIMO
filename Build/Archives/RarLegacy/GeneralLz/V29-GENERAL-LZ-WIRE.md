# Legacy RAR v29 general LZ reading profile

## Scope and provenance

This specification extends the frozen literal-only profile. Its exact outer boundary carries through. The seven-byte legacy marker starts at byte zero in one physical volume. The 13-byte main header has flags zero, and exactly one ordinary regular-file record using an ASCII filename follows it. The file flags are `0x8000`, the unpack version is decimal 29, the method is `0x33`, the dictionary code denotes 64 KiB, and the file declares positive output size, packed extent, and output CRC-32. The validated end record has flags `0x4000` and ends at physical EOF. Existing filename, header CRC, path, host-attribute and range checks apply. The qualified member starts with fresh state and may contain several LZ tables. Archive writing, archives containing several file records or service records, other method IDs or dictionary sizes, split files, solid dependencies, encrypted members and headers, PPMd, and VM filters remain outside this profile. [V29-LITERAL-ONLY-WIRE.md](../LITERAL-V29.md).

The RARLAB technical note documents container fields. Schiller's published description identifies the v29 LZ and PPMd branches. Roshal's published compression description establishes that short matches can have length two. The packet table sizes and command rules below come from controlled RARLAB 6.24 producer archives and from authored wire fixtures checked for exact bytes using RARLAB 7.23 and independently maintained 7zz 26.06. The maintained libarchive 3.7.2 result is recorded separately where it disagrees. No decoder or encoder implementation source was inspected or used. The observer consumes native bytes against independently supplied expected plaintext and does not provide production decoding code. Fixture generation uses inert deterministic byte strings. [RARLAB technical note](https://sources.debian.org/src/rar/2%3A4.0.b3-1/technote.txt/#L305), [Schiller's format notes](https://codedread.github.io/bitjs/docs/unrar.html#unpack29), [Roshal and Salomon, §3.20](https://link.springer.com/chapter/10.1007/978-1-84628-603-2_4).

## Bit order and tables

Read packed bits most-significant first. A table starts on an octet boundary. Its first bit selects mode. `0` is LZ and `1` is PPMd. In LZ, the second bit selects the previous expanded lengths (`1`) or a zero-filled baseline (`0`). The qualified first table uses `00`. A later LZ table in the same file may use either baseline. For `01`, the baseline is the complete previous 404 expanded lengths.

Read the 20 precode lengths as in the literal brief, including the zero-run representation at nibble `15`. Construct canonical Huffman codes in symbol order among equal lengths. Length zero declares no code. Expand exactly 404 lengths with the current precode:

| Precode symbol | Result |
| --- | --- |
| `0–15` | Add to the corresponding baseline length modulo 16. |
| `16` | Read 3 bits, add 3 and repeat the previous **expanded** length that many times. |
| `17` | Read 7 bits, add 11 and repeat the previous **expanded** length that many times. |
| `18` | Read 3 bits, add 3 and append that many zero lengths. |
| `19` | Read 7 bits, add 11 and append that many zero lengths. |

A run may cross alphabet boundaries during expansion. It may never run beyond 404 positions or repeat a missing preceding length. Partition the expanded lengths into these independent canonical alphabets. Symbol numbers within each alphabet are local to it.

| Alphabet | Half-open range in expanded declaration | Local symbols |
| --- | --- | --- |
| Main | `[0,299)` | `0–298` |
| Distance | `[299,359)` | `0–59` |
| Low distance | `[359,376)` | `0–16` |
| Recent length | `[376,404)` | `0–27` |

The precode and main alphabet must be present and complete. A secondary alphabet may declare all zero lengths. This occurs in native files where its operands are unused. An absent precode or main alphabet, an operand that needs an absent secondary alphabet, an unreadable code, and an oversubscribed tree are corrupt. A nonempty, prefix-free, incomplete alphabet is outside this complete-tree profile and is unsupported. Independently verified native readers accepted the retained incomplete-prefix control. Reset the stored low nibble to zero and the low reuse count to zero on **every** accepted LZ table. A same-member table change preserves output history, the most recent complete match, and all four recent distances. The table reset and the dictionary reset are independent.

## Main command stream

Initialize the output history, previous match, and four recent-distance slots to empty for a new non-solid member. A literal appends exactly one byte and does not change match recency. Copy matches sequentially from `distance` bytes behind the current output position so overlap works. A match updates the previous pair to its actual distance and output length, including any correction applied to a newly encoded distance.

| Main symbol | Interpretation |
| --- | --- |
| `0–255` | Literal byte. |
| `256` | Read one bit. `1` means a new table in this member. Skip to the next byte boundary and parse the table there. Padding at such a transition is ignored, with all-zero and all-one padding verified. `0` is an end-of-member indication and is followed by one further bit for the next member's table state. `00` and `01` terminate the sole member. No next-member state is applied by this profile. |
| `257` | VM/filter command. Outside this profile. Do not process or interpret its program. |
| `258` | Copy the previous match again with its actual distance and length and no operands. Keep the recent-distance order. |
| `259–262` | Select prior distance at zero-based index `symbol − 259`, move the selected distance to the front, then read a local symbol from the recent-length alphabet and a raw length operand as below. |
| `263–270` | Copy exactly two bytes. Read the indicated short-distance operand and insert that distance at the front of the recent list. |
| `271–298` | Read an output length via local slot `symbol − 271`, then read the normal distance representation. Apply the documented length correction and insert the distance at the front of the recent list. |

An insertion shifts all previous entries back and discards the fifth entry. Inserting a distance already present does not remove its earlier occurrence. Moving a selected prior index to the front preserves the relative order of the other entries. A previous-match command requires an actual earlier match. A recent-distance command requires an occupied slot. New and short matches update the previous pair. Selecting a prior distance with a new length updates the previous pair as well.

### Length and distance operands

Raw fields are unsigned and most-significant first. A zero-bit field has value zero and consumes no bits.

Both length families use the same local-slot progression. For slots `0–7`, extra width is zero. For slots `8–27`, extra width is `1 + floor((slot − 8) / 4)`. The base starts at 2 in the recent-length alphabet and 3 for a new-distance command. Advance the base by `2^width` at each preceding slot. Add the raw extra field to this base. The recent-length raw range is 2–257 and the new-distance raw range is 3–258. Recent-length commands use the raw length unchanged, including when reusing a distance above the new-distance correction threshold.

| Short main symbol | Distance base | Raw width |
| --- | --- | --- |
| 263 | 1 | 2 |
| 264 | 5 | 2 |
| 265 | 9 | 3 |
| 266 | 17 | 4 |
| 267 | 33 | 5 |
| 268 | 65 | 6 |
| 269 | 129 | 6 |
| 270 | 193 | 6 |

For a normal match, read the local distance symbol. In the admitted 64 KiB window, only slots `0–31` address legal distances. The extra width is zero for slots `0–3` and `1 + floor((slot − 4) / 2)` for `4–31`. The base starts at 1 and increases by `2^width` for each preceding slot.

- For widths `0–3`, add the raw field of that width to the base. This does not change the low-nibble state.
- For widths of at least four, first read `width − 4` raw high bits and add `16 × high`. The lower four bits come from the low alphabet when the reuse counter is zero. Low symbols `0–15` replace the remembered nibble and contribute that value. Symbol `16` contributes the remembered nibble and arms reuse for the next 15 wide normal-distance commands. While that counter is nonzero, contribute the remembered nibble, consume no low-alphabet bits and decrement the counter. Short, narrow, literal, and recent-match commands leave the nibble and counter alone. A first such reuse command before any explicit nibble uses the table's initial zero.
- Add one to the raw length of a new-distance command if its resolved distance is at least 8,192 in this profile. This correction applies to no other command. The first corrected length is verified separately at distances 8,191, 8,192 and 8,193. The upper dictionary profile and any correction beyond the admitted 65,536 distance remain unresolved here.

## Completion and failure conditions

Each literal and match requires space within the declared uncompressed extent and limits. Match distance must be at least one, at most 65,536, and at most the bytes already output for this member. Detect missing history and uninitialized previous or recent entries as corrupt within the qualified profile. Use the existing archive limits, cancellation handling, and safe staging of entry output. Check output size and file CRC-32 before successful publication. After the terminal's second bit, the qualified original physical extent ends with zero to seven zero bits up to the nearest byte boundary. Require the exact packed extent. A trailing extra byte or a truncated terminal is outside the qualified framing even when a native reader stops once its output buffer is full. An intermediate same-member table may only start within the physical packed limit. A supported frame containing PPMd mode or a main 257 command is unsupported as soon as the feature is determined. A malformed in-profile code, operand, bit extent, distance, output extent or CRC is invalid.

## Evidence map

- `native-exact` holds deterministic RARLAB 6.24 output and input with pinned native member testing and extraction, followed by matched semantic traces in `native-traces.json`.
- `authored-exact/two-*`, `new-length-*`, `new-distance-*` and `repeat-*` exercise the first and last slots, raw bit group boundaries, five match families, and threshold alternatives. A known literal suffix makes competing outputs distinguishable even if a native reader clamps its output to the declared byte count.
- `state-promote-oldest-*`, `state-last-keeps-recent-*`, `state-short-updates-*`, `state-repeat-updates-last-*`, `state-repeat-length-*` and `state-long-repeat-*` discriminate recency updates, copy lengths, replacement and threshold behavior.
- `state-low-repeat-count-*` compares 14, 15, 16 and 17 implicit uses, changes the explicit suffix nibble independently, and interposes narrow and short commands in a live reuse run.
- `later-align-*` uses different main tables to distinguish fresh and retained tables, tests byte alignment and meaningful pad values, and uses the previous match after rebuilding the tables. `later-post-delta-*` distinguishes expanded repeats and zero runs from baseline deltas. `later-low-*` proves both low fields reset across table changes. Libarchive 3.7.2 does not reset them consistently in these authored cases. The RARLAB and 7zz outputs agree and are the matching oracles for the documented behavior.
- `boundary-*` distinguishes sound size and CRC, corruption controls and an unsupported command marker. The VM marker case is a token-level exclusion control. It does not claim that its remaining bytes implement a VM program.
