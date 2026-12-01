# RAR5 compressed member wire specification

This specification describes the byte and bit contracts for an independent managed extraction implementation. The evidence contains authored wire fixtures, archives produced by the official command-line archiver, expected plaintext hashes, and observations from two independent executable readers. It leaves the existing RAR5 container reader in charge of archive-level semantics.

The implementation boundary is the packed data area of one unencrypted, non-solid, size-known, regular member in a single-volume RAR5 archive. Methods 1 through 5 select this codec when the compression algorithm version is 0. Method 0 remains a stored member. See [the evidence matrix](officeimo.rar5-interoperability.md) for artifacts, provenance, and unresolved edges.

The [solid and split specification](officeimo.rar5-solid-split-specification.md) extends these codec rules to solid groups and volume sets.

## 1. Container prerequisites

Use the authoritative file header. The RAR5 signature and outer header, CRC, packed length, optional data integrity fields, and flags are specified by RARLAB. File names, paths, links, service records, archive comments, encryption and extraction publication remain the container's responsibility. The codec consumes exactly the file header's packed data area and receives the declared unpacked size and dictionary requirement. A file block's data ends before the next container header. [RARLAB format note](https://www.rarlab.com/technote.htm)

The compression information is a RAR variable integer. Count its bits from zero:

| Bits | Meaning for this profile |
| --- | --- |
| 0–5 | Algorithm version. Require 0. |
| 6 | Solid continuation. Require clear. |
| 7–9 | Method. Accept 1 through 5 here. |
| 10–14 | Dictionary exponent N. Version 0 permits 0 through 15. The data advertises 131,072 × 2^N bytes. |
| 15 or higher | Version-1 or reserved information. Exclude from this profile. |

The minimum advertised dictionary is 128 KiB. This first qualified profile accepts a declared dictionary through 64 MiB, further bounded by the configured workspace maximum. Artifact evidence verifies every distance category from 0 through 51 at its range endpoints. That includes a copy at exactly 64 MiB in a declared 64 MiB dictionary. The version-0 format allows declarations up to 4 GiB. Dictionaries above 64 MiB are outside this delivery profile. Compute capacities in a wide, checked integer before considering any allocation.

Exclude RAR4, algorithm version 1 (including version-1 dictionary encoding that selects the older algorithm), archive or member encryption, any archive designated as a volume or solid, file data split between volumes, unknown unpacked size, unsupported integrity methods, and redirection/service payloads from this codec entry point. These exclusions define this first profile. They make no changes to existing stored-member or metadata behavior.

## 2. Compressed block framing

Every block starts on a byte boundary. Its header contains a flags octet, a check octet, and one to three size octets. All the octets in this header, including the check, XOR to 0x5A. Interpret the size octets, low octet first, as a count B of block-body octets, excluding this header. A strict profile requires B ≥ 1.

| Flag bits | Meaning |
| --- | --- |
| 0–2 | One less than the count of meaningful high bits in the final body octet. |
| 3–4 | One less than the number of size octets. Reject value 3. |
| 5 | Reserved for this profile. Reject when set. |
| 6 | Final compressed block in the file. |
| 7 | Fresh Huffman-table description at the start of this body. |

Read body bits high to low in each byte. The body contains 8 × (B − 1) + 1 + (flags & 7) meaningful bits. Unused low bits of the last octet have no semantic value. A following header starts at the next octet even when the last symbol ended mid-octet. An announced bit limit applies to every field, including table runs, Huffman codes, match suffixes, and filter descriptors.

At the beginning of a non-solid member there are no tables. Its first block must provide tables. Later blocks may reuse the most recent tables or replace all of them. Replacement has no effect on the raw dictionary, recent distances, most recent match length, or queued filters. There is no end symbol in the main alphabet. The bit count determines the block boundary, and the final flag determines stream completion.

These rules are exercised independently by one-, two- and three-octet size fields, set padding bits, a later block without tables, and new tables as both a grammar and history boundary. The official producer fixtures establish framing across 34 successive blocks for each method.

## 3. Huffman alphabets

Construct canonical codes from lengths, with a zero length indicating that a symbol is absent. Within a length, assign increasing code values in increasing numeric-symbol order. The first code at width one is zero. For every subsequent width, its first code is twice the sum of the previous width's first code and its count of assigned symbols. Read the necessary high-to-low bit prefix and resolve it to a unique symbol. Actual code widths are at most 15.

Reject oversubscribed codes. A table may have unused prefixes, as demonstrated by an authored underfull main table used solely on its assigned prefixes. Reject a prefix that has no assignment if the stream attempts to use it. A wholly absent auxiliary alphabet can be carried when that role is unused. Using it in a token is invalid.

### 3.1 Precode

A table description starts with lengths for symbols 0 to 19 of a precode. Each entry normally consumes a four-bit length. The four-bit value 15 also takes a four-bit parameter. Parameter zero gives this symbol a literal length of 15. A nonzero parameter n represents n + 2 entries of length zero starting with the current entry. Exactly 20 lengths must result. A run may end at the last position, and an overrun is invalid.

### 3.2 Code-length message

Use the canonical precode to read the combined lengths of the main, distance, low-distance, and repeat-length alphabets in that order:

| Alphabet | Length count | Role |
| --- | --- | --- |
| Main | 306 | Literals, filter commands, repeat commands, and new match lengths. |
| Distance | 64 | Distance categories for new matches. |
| Low distance | 16 | Low four bits of distances that use at least four suffix bits. |
| Repeat length | 44 | Length categories for recent-distance matches. |

The code-length message has exactly 430 entries. Interpret its symbols as follows:

| Precode symbol | Entries added |
| --- | --- |
| 0–15 | One entry of this length. |
| 16 | Repeat the preceding length 3 + the next 3-bit value times. |
| 17 | Repeat the preceding length 11 + the next 7-bit value times. |
| 18 | Add 3 + the next 3-bit value zero entries. |
| 19 | Add 11 + the next 7-bit value zero entries. |

The previous length is the most recent entry in the combined sequence, including zero after a zero run. The repeat-length-after-zero-run fixture directly verifies both short and long repeats immediately after zero runs. Runs can span alphabet boundaries. The previous entry must exist for symbols 16 and 17. Reject a run that would exceed the target count. Lengths are absolute in each fresh table description. A prior block's lengths are never added or used as the baseline for a replacement.

## 4. Raw byte history

The decoder starts each member with zero produced bytes, no recent distances, and no previous match. A literal appends its byte to the raw history. A match of length L and distance D copies L bytes from successive source positions starting D bytes behind the current raw output position. Its writes become immediately readable by the same match, so copying a long run at D = 1 is defined. Input limits and output bounds apply throughout.

The history contains raw, pre-filter bytes. If a filter changes output already in history, a later match still observes the original bytes. Keep the history and pending filtered output logically independent. For a bounded circular buffer, distinguish the amount of valid raw history from its allocation capacity and retain the latest declared dictionary window without overwriting data still needed for a filter.

Require 1 ≤ D ≤ the declared dictionary capacity and D ≤ raw bytes already produced by this member. A reference reader may produce zeros outside that history under some inputs. The constraints here are deliberate strict-profile rules. See [the boundary observations](officeimo.rar5-interoperability.md#boundary-observations).

### 4.1 Main tokens

| Main symbol | Effect |
| --- | --- |
| 0–255 | Append this raw literal byte. |
| 256 | Queue a post-filter descriptor. No raw bytes are appended by this token. |
| 257 | Copy the most recent match length at the most recent distance. Requires a prior match in this profile. |
| 258–261 | Select recent-distance index 0–3 respectively, move that distance to the front, and copy a length encoded in the repeat-length alphabet. |
| 262–305 | Decode base length from category symbol − 262, then a distance and its possible length increment. Move the new distance to the front. |

Recent distances form an ordered list of at most four valid distances. A new distance shifts the preceding positions right and drops the oldest position if full. A selected recent distance becomes position zero, and positions formerly ahead of it shift right by one. A new distance already present is still the result of a new match token and uses new-match insertion. The duplicate-distance fixture distinguishes insertion from removing the previous occurrence. The last-match length is the actual copy length, including a new match's length increment if present. A 257 match reuses that length without reading a length field or recalculating a bonus.

Reject a selected recent position that has never been initialized. The next raw byte after a match is the position immediately after its full length. Filter commands and literals leave the recent-distance list and last-match length alone.

### 4.2 Length categories

For category S from 0 through 7, the base copy length is S + 2 with no suffix. For S from 8 through 43, set K = floor(S / 4) − 1. Read K bits as an unsigned suffix U. The base length is 2 + (4 + (S mod 4)) × 2^K + U. This maps the last category's largest suffix to a base length of 4097.

A new match gets its category in the main token. A recent-distance match gets its category from the repeat-length Huffman alphabet. Both use the same suffix rule. Only a new match can extend that base length based on distance.

### 4.3 Distance categories

Read category D0 in the distance alphabet. For D0 from 0 through 3, the actual distance is D0 + 1. For other categories set K = floor((D0 − 2) / 2). The actual distance is 1 + (2 + (D0 mod 2)) × 2^K + U, where U is formed as follows:

- If K < 4, read K direct bits.
- If K ≥ 4, read K − 4 direct high bits and one symbol from the low-distance alphabet. Append that symbol's numeric value as the low four bits. With all 16 low-distance lengths equal to 4, the canonical code equals the numeric symbol and direct reading is equivalent.

A new match adds one byte to its base length for each satisfied condition: actual distance > 256, > 8192, and > 262144. The increments add together. A recent-distance match always uses its own base length. A 257 token repeats the actual prior match length. Category 51 ends at the qualified 64 MiB bound. Categories 52–63 start beyond the accepted window. Reject these and any distance exceeding the declared capacity or actual available history. The full version-0 arithmetic extends to 2^32 and requires a wide integer if ever implemented.

## 5. Filters

A filter affects the final output and leaves the raw history unchanged. A descriptor starts after main symbol 256 and gives a forward offset from the current raw output position, the region extent in bytes, and a numeric type. The offset and extent each start with a two-bit value one smaller than the integer's octet width. Read one through four eight-bit fields in least-significant-octet-first order. Since the descriptor starts in a bitstream, these fields need not be aligned to a byte boundary. The type is a three-bit value. For type 0, read five more bits and add one for the number of channels.

The region start is the raw output position at the descriptor plus its forward offset. Work in member-relative coordinates. Filter descriptors may precede their data by multiple blocks. Deliver ordinary bytes in order, then deliver each complete filter region in its transformed form. Schedule descriptors in target order. Each new start must be at or after the preceding scheduled end, so adjacent regions are allowed. Use checked region arithmetic, a declared output bound, a finite queued-filter and workspace limit, and reject overlap, zero extent, unsupported type, and incomplete regions. A 4 MiB DELTA extent is verified. Use that as the initial profile's maximum filter extent. The behavior of larger extents and the native reader's precise queue ceiling are outside the demonstrated contract.

### 5.1 Type 0, DELTA

The raw region groups bytes by channel instead of by final position. Read the channel groups in order, each taking the number of output positions with that channel's index modulo channel count. Inside a group, start a byte accumulator at zero. Subtract the next raw octet from the accumulator modulo 256, then place the resulting byte at that channel's next output position. Reset the accumulator for each new channel. This covers ragged final groups and count 32.

The official reader also accepts correct DELTA data of lengths 1 through 3. The tested libarchive build rejects those lengths. The primary RAR profile can accept such short regions, with the disagreement visible in the evidence. Both readers agree on exercised lengths from 4 upward and on the 4 MiB case.

### 5.2 Types 1 and 2, x86

Type 1 recognizes the literal opcode byte 0xE8. Type 2 recognizes 0xE8 and 0xE9. Scan the region byte by byte. An eligible opcode needs four following bytes within the region. Interpret those four bytes as one little-endian unsigned word. Let P be the member-relative offset of the first operand byte, reduced modulo 2^24. Let A be the unsigned word:

- For A < 2^24, subtract P modulo 2^32.
- For A ≥ 2^24 when A + P ≥ 2^32, add 2^24 modulo 2^32.
- Leave the word unchanged in the remaining cases.

Write the operand using little-endian byte order, then continue after the complete instruction. This prevents operand bytes from starting overlapping instructions. A tail without four complete operand bytes stays unchanged. The position reduction was checked by deliberately starting a filter at member offset 16,777,216.

### 5.3 Type 3, ARM

Scan groups of four bytes starting at the region's first byte. A group whose fourth byte equals 0xEB is transformed. Read its first three bytes as a 24-bit unsigned little-endian operand. Subtract floor(member-relative instruction start / 4) modulo 2^24, retain the fourth byte, and write the changed low three bytes in place in the delivered output. Leave other groups and an incomplete tail unchanged. An authored fixture covers a region beginning at member offset seven and an operand underflow.

## 6. Completion and published output

A successful managed read verifies every byte and bit boundary that this profile defines. All of the following are required before releasing bytes to the caller:

1. A block marked final completes at its exact announced bit boundary.
2. The end of that block's body is the end of the container's declared packed area. Bytes between that body and the next archive record are invalid if they are inside the member's packed area.
3. Raw byte count and filtered byte count equal the declared, known unpacked size. Filters only change values and retain length.
4. All scheduled filters completed in order and no pre-filter bytes remain pending.
5. Every present supported member checksum matches the final filtered bytes. Size and bounded decoding still apply when the archive declares no checksum.

If a malformed or unsupported member fails these conditions, the error must occur before publication. Check packed reads, length arithmetic, data structures, work budgets, and cancellation throughout. Use the existing OfficeIMO verified-read and extraction staging semantics. Select limits at the archive/session layer and charge the same operations whether a member is read into a stream, copied, or extracted. This specification does not establish particular resource defaults.

Some permissive readers ignore a missing final flag, a last symbol that crosses the announced bit boundary, trailing packed bytes, a mismatched declared size without a checksum, or an unfinished filter. The strict requirements above are product policy informed by the observed behaviors. The [evidence matrix](officeimo.rar5-interoperability.md) preserves the distinct responses.
