# RAR5 solid and volume continuation wire specification

This specification extends the RAR5 compressed-member baseline. Its rules apply to unencrypted, size-known regular-file members using RAR5 algorithm version 0, methods 1–5, and declared dictionary sizes up to the configured limit, with a 64 MiB ceiling. Stored data retains the established RAR5 container contract. The file-level compressed-block grammar, code tables, literals, matches, filters and strict completion come from the pinned baseline. [Baseline specification](officeimo.rar5-wire-specification.md) · [Published RARLAB container note](https://www.rarlab.com/technote.htm)

## 1. Logical member, physical part and solid group

A logical member is one file in the reader's inventory and extraction interface. It has one unpacked length, one output position origin and one terminal compressed-block marker. One or more physical parts provide its packed data. A solid group is an ordered run of compressed logical members sharing state. Physical parts change input boundaries. Logical members delimit validation and filters. Group starters reset the codec.

The archive main header's solid flag describes the archive. The file's compression information solid bit controls whether a compressed logical member starts or continues a group. A qualified solid archive can contain several groups. A regular member remains a single file across continuations, including when a later part and the first part of the next regular member share a volume.

## 2. Solid state

### 2.1 Group starters and continuations

A compressed member with a clear solid bit is a starter. Initialize an empty raw history and output coordinate, no active Huffman codes, no initialized recent distances, and no last match length. The first compressed block requires fresh Huffman tables. A later starter uses its own dictionary declaration and discards all prior group state.

A compressed member with a set solid bit requires an available and verified earlier starter. Preserve its group's raw-history positions and valid history bytes, active Huffman tables, four ordered recent distances, and actual last match length. A continuation can reuse those tables in its first compressed block. If it installs fresh tables, dictionary and match state are preserved. In particular, a continuation can emit a repeat or new match against earlier raw group history before emitting a literal of its own.

Use the group's accumulated raw position for distance and history bounds. Reset the member-local raw and output positions for length, integrity and filtering. Verify each member separately using its own known output length and all declared checksums. A predecessor may fail even when the selected member's nominal bytes could be produced. Dependent output is available only after the necessary predecessor verification and the selected member's validation succeed.

### 2.2 Dictionary capacity

The version-0 dictionary declaration is 128 KiB multiplied by a power of two as defined in the baseline. The group's window capacity comes from its starter and stays fixed. A continuation with a smaller declaration may keep using bytes in that larger effective window. Check its distances against the actual group capacity and available group history. For example, an authored 512 KiB group successfully uses a distance of 300,001 bytes in a successor declaring 256 KiB.

A continuation whose declared window exceeds its starter's capacity is outside the profile. It is an unsupported change even when its data would fit the old window. A fresh starter can choose another allowed window. Prove the resource limit before allocating. The baseline separately qualifies the one-member 64 MiB distance ceiling. The solid-window fixtures exercise the cross-member state with a 512 KiB window.

### 2.3 Stored, empty and ancillary records

A native stored regular-file interleave with its solid bit set contributes no bytes, tables, matches or positions to the compressed group. Decode and verify it by the stored path when selected. A later compressed member may depend on the earlier compressed state across such an interleave. A compressed dependency across a stored regular member with a clear solid bit is outside this profile because readers disagree on the authored case. A clear-bit stored member does not become a compressed starter and remains independently readable.

Decode an empty compressed member's framed bytes and verify exact completion. It can replace the active Huffman tables even though it produces no output, and it retains prior matches and raw history. An empty framed continuation is different from a stored empty member. The unframed zero-packed-byte compressed representation is outside this qualification.

Use the existing metadata path for directories and service headers. Metadata contributes no decoded bytes to the codec. The independent evidence includes directory interleaving and separate unknown-service observations with divergent reader acceptance. This specification does not introduce solid state across service payloads or new service decoding.

### 2.4 Filters and reads of selected files

Filter positions are member-relative. The file starts with no pending filters and a new descriptor-order boundary. Its raw bytes may be copied from prior history, which remains pre-filter data after delivery of transformed output. At completion every filter must have been applied. An incomplete region is invalid before the subsequent member can depend on that state. It cannot be carried into another logical file. A physical split does not reset pending filters because it is inside one member.

For a selected member, start decoding at its nearest required starter and walk required compressed predecessors in archive order. Process required unselected predecessors into a bounded internal sink for integrity and state. Charge that decoding against ordinary budgets and honor cancellation. Earlier unrelated groups and later unselected members are beyond that selection's decode. When several requested files use a group in one operation, process that group's needed prefix in one ordered pass where the established API permits. Publication and error behavior follow the existing verified-member and extraction staging contracts.

## 3. Ordered volumes and logical packed bytes

The supplied set is ordered by its main archive headers. The first volume declares a volume and has implicit ID zero. A successor declares a volume and supplies the next zero-based volume number. A nonfinal volume's end header announces another volume with end flag bit 0. The final volume clears it. Volume paths alone do not establish order or identity.

Within a file header's common flags, bit 3 indicates continued from the preceding volume and bit 4 indicates continues in the next volume. Considering just those bits, a split logical member uses first = 0x10, middle = 0x18 and final = 0x08. An unsplit logical member has neither. While a split chain is open, the first type-2 file header of each successor volume must continue it. After its final part a volume may start ordinary unsplit or split members. The complete supplied set closes every pending chain.

The outer Data size delimits the current part's packed bytes. The known unpacked size is the whole logical file's length. The first header supplies inventory identity, size and metadata. Its continuation records must match the name, known unpacked size, complete compression information including solid bit, host and regular-file class under this profile. Native CRC, BLAKE2sp, and solid-split specimens all repeat those fields. File-header CRCs separately protect their own headers.

The logical packed input is the physical Data areas concatenated in order. Codec header bytes, body bits, code tables and token codes can straddle these cuts. A cut contributes no virtual terminator, padding, table reset or member position reset. Decode and require exact block and stream completion over the aggregate. Part boundaries and archive end markers do not add bytes to the compressed input. An unsplit regular member in a volume uses one physical extent and follows the same per-member codec and group rules.

## 4. Data integrity and combined solid split

For every nonfinal part, verify each declared data CRC-32 or BLAKE2sp digest over exactly that part's packed bytes. The final part's declared integrity applies to the whole logical file's unpacked, filtered bytes. An unsplit member has the same unpacked checksum domain. A final check cannot stand in for an earlier piece check. These domains are established by independent calculation against native records. The strict profile checks them even where some reference readers ignore a corrupted intermediate checksum. [RARLAB checksum fields](https://www.rarlab.com/technote.htm)

A solid compressed member may span volumes. It enters the logical codec once with its group's prior state, uses the entire physical part sequence as one continuous stream, finishes verification once and leaves state for the next solid member. A later member can start after a final part in the same volume. The native combined fixture includes a split starter, a split continuation whose first block uses carried tables, and an unsplit continuation. RAR, 7-Zip, and independent libarchive with explicitly ordered volumes reproduce each member exactly. A cut is never a group break.

## 5. Rejection and qualification boundaries

Report structural failure for a missing group starter or required state, incompatible continuation fields, an incomplete or misordered part chain, incorrect volume or end-marker sequence, invalid framing, unavailable actual distance, unfinished filter, wrong size or checksum failure. Diagnose the logical member and part or volume where available. Treat beyond-profile codecs, above-limit dictionaries, unsupported solid window growth, and dependencies across a clear-bit stored regular header as unsupported. Existing resource-limit and cancellation contracts apply separately.

Encrypted archives or data, unknown output sizes, RAR4, algorithm version 1, dictionaries above 64 MiB, and unqualified service payloads are outside the profile. The retained evidence distinguishes native producer compatibility, authored edge proof, tool limits and strict policy choices. Exact authored cuts inside a packed block header, code lengths and a literal code were accepted by RAR and 7-Zip, which has documented UnRAR ancestry. The tested independent libarchive binary reproduced the native sets but rejected those very small authored physical cuts. [Evidence, fingerprints and reproduction](officeimo.rar5-solid-split-interoperability.md)
