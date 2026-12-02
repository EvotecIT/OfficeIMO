# Standalone solid legacy RAR29 LZ

## Qualified envelope

This specification extends the frozen RAR29 LZ grammar to solid groups with one physical volume, clear headers and members, ASCII archive paths, method `0x33`, unpack version 29 and the 64 KiB compressed dictionary code. The underlying record offsets, path constraints, header CRC, and end checks come from the established legacy RAR envelope. Per-file packed and decoded sizes remain independent. [General LZ grammar](../GeneralLz/V29-GENERAL-LZ-WIRE.md) · [Non-solid multi-member envelope](../MultiNonsolid/V29-MULTI-NONSOLID-WIRE.md).

RARLAB's published note documents the archive solid flag and the file dependency bit. The group boundaries and continuation data grammar below were qualified with real RARLAB 6.24 producer archives, known-plaintext traces, and separate authored wire alternatives read using RARLAB 7.23 and 7-Zip 26.06. The report also records libarchive 3.7.2, which did not decode dependent solid members. No reference decoder or compressor source supplied a rule. [RARLAB's technical note](https://sources.debian.org/src/rar/2%3A4.0.b3-1/technote.txt/#L413).

- The seven-byte legacy marker starts at byte zero. The checked type-`0x73` main header is 13 bytes and has flags `0x0008`. An outer solid flag alone does not determine the individual group boundaries.
- For a qualified compressed file, `0x8000` means a group start and `0x8010` means continue the active group. The optional checked extended modification-time forms add `0x1000` without changing the solid flag. A native `-s2` specimen uses `0x9000` and `0x9010` with the previously qualified fractional odd-second extension. The position of that extension and its structural validation are inherited from the non-solid envelope.
- Follow type-`0x74` records in physical order. The packed extent starts after the complete file header, including filename and extras. The next header starts at the end of the declared packed extent. A continuation requires a coherent preceding group start and all relevant intervening records. A dependent first physical file has no preceding group and is a malformed topology in this profile. A dependent flag in an archive with a clear main solid bit does not activate this profile.
- End with the checked seven-byte type-`0x7b` record with flags `0x4000` at physical EOF. Split flags, encrypted records, high size fields, other compression methods, dictionary sizes, generation tags, service records, links, and other footer forms remain outside this qualification.

## Group, member and table state

A clear per-file solid flag starts a new group. At that boundary reset the LZ dictionary, prior output availability, length baselines, all canonical tables, previous match, four prior-distance slots, remembered low nibble, reuse counter, and any pending continuation hint. Parse a fresh `00` LZ table in the member independent of the last member's terminal selector. Both orderings were verified. A first match that can only succeed using an older group's state is invalid.

At the end of each data-bearing compressed member, main symbol 256 with first control bit `0` terminates the current member. Its second bit describes the start of the next solid continuation, if present. Ignore it for the next group start or archive end. A new member always switches to its own bounded packed range at bit zero. The prevailing Huffman and match state can persist, but physical bit buffers, padding and source positions do not.

| Preceding compressed terminal | Continuation input | State |
| --- | --- | --- |
| `00` | Read a main command at bit zero using the preceding member's final canonical tables. | Preserve all expanded lengths and tables, the group window and valid history count, previous match, all four prior distances, low nibble, and remaining low reuse count. |
| `01` | Read a table declaration at bit zero before the first command. In LZ, `00` declares widths against zeros and `01` declares deltas against the preceding member's final expanded widths. | Replace canonical tables. Reset the low nibble and reuse counter. Preserve the group window and valid history count, previous match, and four prior distances. |

These are different wire positions. The native direct continuation begins with byte `bb`. Its first high bit belongs to a canonical command. Only when the state calls for a table may that first bit indicate PPMd. Do not select a PPMd path, reset, or fallback based on the first byte alone. A first-member old-table request or a supported selector leading to an unqualified codec is outside the supported profile. A malformed in-profile declaration or command stream is invalid.

Inside a compressed member, main symbol 256 plus `1` still aligns to the next byte and starts a table for that member. It does not create an outer file boundary. The original LZ length and distance operand grammar carries through. The copy may address at most 65,536 bytes behind the current group cursor and at most the bytes already present in the group LZ history. A selected member can begin with a match entirely from its predecessor. The previous-match length is its actual corrected output length. The 64 KiB wrap control uses distance 65,536 after decoding 65,557 predecessor bytes and verifies the repeated corrected length.

Per member, reset the decoded output count and CRC to zero before emitting anything. Stop only at an exact decoded length, verified CRC and valid terminal. Require at most seven zero pad bits to the exact packed range end. Both native readers tolerated the authored extra packed byte. RARLAB also tolerated a terminal truncation in one control. The managed framing is strict for both controls. No subsequent member borrows those packed bytes.

## Dependencies and integrity

The decoded CRC-32 field covers the output bytes of the current member only. It excludes previous member data, packed bytes and another member's decoded bytes. Header CRC and structural range validation cover every outer record. To verify or publish a dependent selected member, start at its own group reset and consume all necessary preceding LZ members in physical order before the selected member. Verify the complete size, CRC, terminal, and range of each such predecessor, even when its bytes are used only for history. A failed predecessor does not produce trusted decoder state. Avoid recharging or exposing predecessor output as selected output, and keep actual predecessor decode work within the shared operation limits.

In `control-first-data-crc`, RARLAB returns exact B with success when selecting B alone even though A's claimed CRC is wrong. 7-Zip returns B's bytes and an error. Both fail whole-archive testing. A later clear-flag C remains independently readable across A's bad data. A change to a predecessor's decoded history can also make B's output CRC fail, even after the predecessor CRC is repaired. The managed check of required predecessor CRCs is an explicit integrity requirement.

Discovery may continue past an unsupported, structurally trustworthy group. A later reset is independent. For a dependent target, an unsupported compressed predecessor makes the required group prefix unsupported. Validation of the outer archive retains the existing structural failure rules. The reader must not use a partial or wrong-CRC prefix to publish a target.

## Store interleaved with LZ

The measured solid Store combination uses ordinary Store records and a separate active LZ history. RARLAB `-s -ds -msSTO` produced LZ, Store and LZ with flags clear, set and set. The third member's initial copy has distance 16,412, exactly the first LZ member's output length. Its 512 intervening stored bytes would make this distance produce different output. The known-plaintext trace fits only when excluding those Store bytes.

- A Store member with its solid flag set may appear after the clear LZ group start. It uses its own stored sizes and CRC when read. Skipping it across a dependent LZ path preserves the preceding LZ terminal hint, tables and all history and match state. Store adds zero bytes to the LZ cursor. Authored `00` and `01` cases accept the predicted output without Store bytes and reject matching against a window including them.
- An independent Store entry can precede a later clear LZ group. The native leading Store arrangement uses flags clear for Store and the following LZ start, then set for the next LZ continuation. The clear LZ record independently initializes its own group. A dependent compressed start following a clear Store without a clear LZ start is outside this qualified topology.
- Check the Store header and extent even when its own output is unselected. Its CRC still governs selected Store reads and whole-archive verification. Its decoded data is not a necessary predecessor for an LZ selection. The data-CRC control returned exact C with success in RARLAB, and exact C plus an error in 7-Zip, showing that native predecessor integrity policies differ. The managed profile requires all necessary LZ predecessor CRCs and every selected member's CRC.

The authored clear Store between independent LZ starts succeeds. When the following file instead claims continuation of the earlier LZ across that clear Store, RARLAB and 7-Zip disagree. Leave that topology outside the profile. Both tools accept a fresh LZ table in a file marked dependent immediately after a leading Store, but no genuine producer emitted that shape here. The qualified arrangement uses a clear first LZ file.

## Native group evidence

The native `-s2` fixture uses per-file flag pattern clear, set, clear, set and per-file packed lengths 14,395, 59, 14,395 and 59 bytes. Its four expected outputs are each 16,412 bytes. The two reset frames byte-match each other, and the two continuation frames byte-match each other. In each reset frame the checked terminal command starts at relative packed bit 115146 with selector `00` and seven padding bits. In each continuation the first main command is at bit zero and matches from distance 16,412. Its terminal starts at bit 460 with selector `01` and five padding bits. Native `-s` instead emits one clear flag followed by three dependent flags and uses selectors `00`, `00`, `00`, `01`.

| Record | Header starts | Packed starts | Next record starts | Output CRC-32 |
| --- | ---: | ---: | ---: | --- |
| `A-FIRST.BIN` | 20 | 63 | 14458 | `3057ab36` |
| `B-NEXT.BIN` | 14458 | 14500 | 14559 | `3057ab36` |
| `C-RESET.BIN` | 14559 | 14602 | 28997 | `3057ab36` |
| `D-NEXT.BIN` | 28997 | 29039 | 29098 | `3057ab36` |
| End record | 29098 | — | 29105 | — |

## Remaining boundaries

Unknown compressed methods, recognized PPMd and VM filtering, dictionary sizes above 64 KiB, unqualified extended metadata, the effect of directory or service records on the solid dependency chain, unusual Store-led continuations, legacy compressed generations, encryption, and split volumes remain outside this decoder profile. Discovery can preserve safe outer metadata without treating these records as a qualified LZ predecessor. Legacy compressed volume continuation is a separate qualification.

The [qualification map](README.md) links the 37 frozen cases and the reproducible replay. Known-plaintext traces report separately from the native test and selected-output oracle outcomes.
