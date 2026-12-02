# Legacy RAR29 non-solid compressed volume reading

## Qualification boundary

This profile combines the existing legacy stored-volume envelope and non-solid RAR29 LZ grammar. It qualifies explicitly ordered, non-solid RAR4-marker volume sets produced with RARLAB 6.24. Regular files have ASCII names, known positive sizes represented in 32 bits, Unix host and regular attributes, unpack version 29, method `0x33`, and dictionary code 0 for 64 KiB. Header extras, encryption, additional record types and alternate compressed member generations are outside this profile.

The research used RARLAB 6.24 as a black-box producer, RAR 7.23 and independently maintained 7-Zip 26.06 as readers, an original standard-library envelope observer, and a prior clean-room trace against known plaintext. The split observer reads fields and checksum domains. It never uses native implementation code. [Stored envelope](../README.md#split-members-and-volume-boundaries) · [Frozen general LZ grammar](../GeneralLz/V29-GENERAL-LZ-WIRE.md) · [RARLAB technical note](https://sources.debian.org/src/rar/2%3A4.0.b3-1/technote.txt/#L305)

## Ordered physical envelope

- Each supplied physical volume starts with `52 61 72 21 1a 07 00` and a valid 13-byte type-`0x73` main record. RAR 6.24 new naming produced `set.part01.rar` through `set.part06.rar`, with main flags `0x0111` first and `0x0011` thereafter. Old naming produced `set.rar`, `set.r00`, `set.r01`, `set.r02`, with `0x0101` first and `0x0001` thereafter. The path number and represented volume number have distinct bases. Preserve existing ordering and naming bounds.
- An ordinary type-`0x74` file header has common long-block bit `0x8000`, possibly with split bits `0x0001` and `0x0002`. These respectively mean continuation from a previous volume and continuation into the next. The first, middle and terminal parts use `0x8002`, `0x8003`, and `0x8001`. A regular one-part file uses `0x8000`. Header length is 32 plus the byte filename length in these specimens. The data begins after the complete header and consumes exactly its represented local packed size. Check header CRC-16, field bounds, and data extent before interpreting the range.
- A file that continues from a previous volume is first in its successor. A file that continues into the next is last in its current volume. Both native sets contain a volume with a terminal part of `A-FIRST.BIN` followed by the first part of `B-SECOND.BIN`. The final volume closes B and contains an independent unsplit `C-TAIL.BIN`. Across physical parts of one file the name bytes, total unpacked size, host, DOS time, method, version, dictionary bits, attributes and other represented non-split flags agree. Local packed lengths and file CRC fields depend on each part.
- Each volume ends exactly at a 20-byte CRC-checked type-`0x7b` footer. The continuation flag distinguishes `0x400f` on nonfinal volumes from `0x400e` on the final volume. The footer fields after its seven-byte common header are a four-byte little-endian whole-volume CRC-32, a two-byte little-endian zero-based volume ordinal, and seven zero bytes. The whole-volume CRC covers the physical bytes from the signature to the end of the last data span, stopping before the footer. The footer itself has its ordinary header CRC-16. The nonfinal specimens all have an open file part. Reject missing or reordered input, inconsistent represented footer data, an unfinished final part, and trailing data under this narrow envelope.

## Logical packed stream and integrity

Concatenate only the indexed data ranges of the physical parts in supplied order. The resulting bytes are the logical compressed member. Earlier and later physical main, file and footer bytes never enter the logical decoder. Retain the logical bit and buffered-byte cursors across a physical seam. A seam is a byte boundary in the logical packed range and can bisect a Huffman code, table header, table expansion or match token. It supplies no padding, alignment, table reset, dictionary reset or terminal indication. A bounded initial table probe can need bytes from more than one physical part.

Start each new non-solid logical member with fresh codec state as specified in the general LZ profile. Scope previous-table lengths, match history, recent distances and low-nibble state to that logical member. Apply the existing same-member table transitions. The observed terminal commands have the next-file bit set and three to seven zero pad bits. Apply the established exact packed completion and decoded-length rules to the complete logical stream, and select each logical member independently.

For a nonterminal physical part, the file CRC-32 field covers the exact local compressed data span. For a terminal or unsplit record, it covers the complete uncompressed logical file. Compute intermediate packed checks separately from the whole-volume footer check and the final decoded file check. Require the exact output length and every applicable checksum before making selected data visible. Bound physical input, metadata, table probes, logical work and private decoded output with the existing archive limits. A repaired packed-part CRC cannot substitute for correct decoding and terminal integrity.

## Exact native and authored evidence

Both native layouts produced the same concatenated packed bodies as the same RARLAB command without volumes. Both independent readers decoded all three original members byte-exact from both layouts with successful tests and extraction. Apart from per-volume and per-file check fields, differences in physical segmentation do not change these packed bytes.

| Member | Decoded bytes | Packed bytes | New layout physical packed lengths | Old layout physical packed lengths |
| --- | ---: | ---: | --- | --- |
| `A-FIRST.BIN` | 41,332 | 21,209 | 8,109 / 8,109 / 4,991 | 12,206 / 9,003 |
| `B-SECOND.BIN` | 50,364 | 25,758 | 3,074 / 8,108 / 8,108 / 6,468 | 3,159 / 12,205 / 10,394 |
| `C-TAIL.BIN` | 649 | 64 | 64 | 64 |

In the new layout A has intermediate CRCs `691ee3a3` and `440f8ce4`, followed by whole decoded CRC `47350d79`. In the old layout the intermediate CRC is `9bc569d3` and the terminal field is the same `47350d79`. The observations record each physical offset and hash, the decoded SHA-256s, all eight native Huffman seam crossings, and physical and logical terminal checks.

Two authored split layouts preserve previously verified packed bytes while moving seams. Both readers reproduced their exact outputs.

- `authored-initial-and-match-seams` uses A's native packed body. Its first part is only two bytes, so the first table spans the first seam. The next seam is at byte 570, logical bit 4560 inside main symbol 269's Huffman code, whose extent is bits 4558 through 4566.
- `authored-retained-table-seam` preserves the previously frozen `authored-delta-repeat-17` body. The second table declaration spans bits 9408 through 10678 and uses retained lengths. The physical cuts at bytes 1177 and 1179 both bisect this declaration. The middle part has only two packed bytes.

## Strict controls and remaining scope

- Both native readers reject a missing or physically relabelled out-of-order middle volume. The checked observer fails before trusting the logical stream.
- Both native readers tolerate the altered repeated name and unpacked length fields with corrected header and footer CRCs. The strict profile rejects these contradictions. A mutated intermediate file CRC with intact packed bytes also yields oracle disagreement. RAR returns exact successful output, while 7-Zip returns exact bytes with an error. Verify the declared interim check independently of reader permissiveness.
- A changed second-part byte with only the whole-volume CRC repaired fails packed-part integrity. Rechecking the local packed CRC, header CRC and whole-volume CRC admits its outer framing but fails the known-plaintext trace and both readers' selected payload verification. B and C remain exact in both readers when selected independently. A later-table seam mutation with all corresponding packed and outer checks repaired likewise gives invalid decoded output. Native commands may emit partial or full bytes before reporting failure.

Hold solid compression and its state transitions, mixed Store or directories within this new compressed-set profile, empty compressed terminal parts, nonfinal volumes closing only complete compressed members, wider dictionaries, other methods, Unicode or extended-time names and metadata, PPMd, filters, encrypted archives, prefixed archives, and alternate historical footer layouts for separate qualification. The previously retained native 256 KiB compressed set corroborates envelope and checksum structure. Its dictionary code is outside this 64 KiB decoding profile.

## Replay

See the [portable replay and retained fixture index](README.md#portable-replay). The repository evidence preserves the frozen observations and all original artifact hashes.
