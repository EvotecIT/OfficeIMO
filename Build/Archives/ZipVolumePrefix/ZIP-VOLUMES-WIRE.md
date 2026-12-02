# ZIP volumes and passive prefixes

This read-only envelope uses [PKWARE APPNOTE 6.3.10] sections 4.3, 4.4, 4.5.3
and 8, and the fixtures in [EVIDENCE.md](EVIDENCE.md). Reuse the owning ZIP
reader's decoders, extraction path policy, and caller limits.

## Input and coordinate systems

| Profile | Usual physical input | ZIP coordinate |
| --- | --- | --- |
| True split | `.z01`, `.z02`, then final `.zip` | Zero-based disk and offset within that disk |
| Byte-sliced | `.zip.001`, `.002`, etc. | Disk zero. Offsets are relative to the joined byte stream. |
| Passive prefix | One file | Disk zero. Offsets can include the prefix or be relative to the embedded archive. |

Use the supplied sequence of nonempty parts. Apply checked prefix sums,
aggregate input and volume limits, metadata bounds, cancellation, and existing
per-entry limits. For true split, translate a disk-local reference with
`base[disk] + relativeOffset`. Require the start to belong to that disk. An
offset at the end of one disk cannot identify a record in the next. Check
lengths before reading their segments. A bounded segmented source avoids
joining all inputs into memory or materializing a rewritten archive.

True-split disk and count fields must match the supplied sequence, including
the classic final disk or ZIP64 total disk count. Physical part lengths can
vary. Info-ZIP produces short non-final disks when the next header cannot
fit there. No padding is implied. A four-byte `50 4B 07 08` marker at the
start of disk zero occupies real offsets. Native `small.zip` uses that same
marker with one part. The marker alone establishes neither multiple disks nor
a member descriptor. The APPNOTE also describes `50 4B 30 30`, which is
absent from this native corpus.

For byte slicing, all ZIP disk fields are zero and the physical boundaries
have no ZIP-level meaning. The native 7-Zip payload crosses all five slices.
A segmented source can also read a header or footer across a slice boundary,
though the native case does not bisect either. A byte-sliced archive has no
built-in total part count. Validate structure and verify member size, codec
completion, and CRC during member operations. Passive inspection cannot
guarantee prior detection of all missing or reordered internal slices.
Filenames can describe the convention. They cannot establish its coordinate
system. If selecting a mode automatically, reject distinct admissible
interpretations. One-part cases share a single coordinate system. Never
discover siblings or reorder the caller's inputs.

## Endings and central directory

All numbers are unsigned little-endian. Search the final `22 + 65,535` bytes
for classic EOCD `50 4B 05 06`. A candidate has the full 22-byte record and a
comment whose length ends exactly at logical EOF. Validate each candidate
under bounded metadata work. The qualified true-split profile places the
entire EOCD and comment on its final disk. The byte-sliced physical layout
does not affect this test against the logical ZIP stream.

Translate central-disk and offset as one address for true split. The admitted
directory consists of consecutive central entries, ending at classic EOCD or
the ZIP64 EOCD start. Walk exactly the stated count and byte span. Each local
and central header, including variable fields, stays on one true-split disk.
The directory may contain complete records on successive disks. Compressed
payloads may cross disks. Central entry order can differ from member order.

Count central entries on the physical disk where each begins. Native
`native-central` has 400 valid total entries, 219 on disk 1 and 181 on disk 2,
and declares 180 on its final disk. Limit the compatibility allowance to a
classic true split directory starting on an earlier disk, exact global count
and byte span, and a final-disk count exactly one below observed. Keep ZIP64
counts strict. No count discrepancy authorizes omitting records. The
resegmented fixture that cuts through a central header is invalid.

### ZIP64 tail and extras

The qualified tail consists of the ZIP64 EOCD (`50 4B 06 06`), its 20-byte
locator (`50 4B 06 07`), and the classic EOCD on the final ZIP disk. The
locator immediately precedes the classic EOCD and supplies a 32-bit disk,
64-bit disk-local offset, and 32-bit total disks. The ZIP64 EOCD declares its
length excluding the first 12 bytes, with a minimum remaining size of 44.
The native V1 record uses 44. Require the extent to end at the locator and
its disk number to match the locator's disk. Use its central disk, offset,
size, and counts, validating non-sentinel classic mirrors. The native streamed
archive uses a ZIP64 tail with unsaturated classic values.

Parse extra field `0x0001` under the normal TLV bounds. Consume central
replacement fields in this order when the corresponding legacy value is
all ones: uncompressed size (8), compressed size (8), local offset (8),
start disk (4). A ZIP64 local size extra carries both sizes, uncompressed
first. Reject absent, incomplete or conflicting required replacements.
The native stream has both local size sentinels, exact extended local sizes,
and no central ZIP64 extra. Archive-level and member-level ZIP64 are separate.

APPNOTE gives the locator its own record-start disk and explicitly pairs the
locator with the classic EOCD on one disk. Both resegmented candidates with a
ZIP64 EOCD beginning on an earlier disk passed the structure observer, one
wholly on that disk and one crossing its seam. All three native readers
declined both shapes. The [split ZIP64 supplement](ZIP64-SPLIT-SUPPLEMENT.md)
qualifies all-masked small archive tails, central ZIP64 member offsets and
start-disk replacements. Prior-disk and cross-disk ZIP64 EOCDs, a split locator
or classic EOCD, and extension semantics still require qualification.

## Members and data descriptors

Resolve each central member's local header with the same coordinate
interpretation. Validate signature, raw name, method, relevant flags, and
lengths under the owning ZIP reader's checks. For structure, sort resolved
local positions to check that member ranges are distinct and never overlap
the next record or directory. Keep source ordinal order in the inventory.
Use the central packed size to bound the logical data stream. A member can
start on a later disk or have data on several disks.

With general-purpose bit 3 set, read the descriptor immediately after the
bounded packed range. Compare the CRC and sizes to the central entry. A
classic descriptor is 12 bytes, or 16 with signature `50 4B 07 08`. A ZIP64
descriptor is 20 or 24, using 8-byte sizes. Use the member's size encoding
and the owning reader's descriptor ambiguity rules. Require exactly one
candidate consistent with expected values and permitted following range.
Archive-level ZIP64 does not select descriptor width. Matching four CRC
bytes alone does not establish a signature. Native paused split ZIP
qualifies a signed 32-bit descriptor. A resegmented fixture splits it
after eight bytes and 7-Zip returns exact bytes. The [split ZIP64 supplement](ZIP64-SPLIT-SUPPLEMENT.md)
also qualifies unsigned classic and both ZIP64 descriptor forms for the
independently verified Deflate layouts.

Keep enclosure and offset selection passive. A member operation verifies
codec completion, sizes, CRC and limits before reporting verified output.
The native consumers sometimes recover one member from an invalid sequence
without verifying the archive as a whole.

## Passive prefix and candidate uniqueness

The single-disk classic prefix remains opaque. Resolve records from validated
archive metadata. Executable formats, filename extensions, and a signature
inside a prefix never authorize loading or executing its contents. The corpus
uses an ELF Info-ZIP stub, and a synthetic MZ-shaped prefix containing decoy
local, central, descriptor and EOCD signatures.

For each terminal-length classic EOCD candidate in the qualified enclosure,
compute `physicalDirectoryStart = EOCDPosition - directorySize`. Then
compute `bias = physicalDirectoryStart - declaredDirectoryOffset`. Require a
nonnegative in-bounds bias, then apply it uniformly to all local offsets.
Archives whose offsets already include the prefix have bias zero. Unchanged
embedded offsets have one positive bias for both directory and member
locations. Check the entire central span, local records and member ranges.
Reject mixed coordinates. Local signature searches and per-entry rebasing
cannot repair a failed interpretation.

Accept exactly one fully admissible interpretation. An invalid decoy is a
failed candidate. Reject distinct admissible interpretations, including a
valid-looking empty EOCD inside the true archive's comment. Exhausted bounds
cannot establish uniqueness. The corpus covers both offset forms, a maximum
comment, malformed and ambiguous EOCD decoys, and mixed offsets. The
[ZIP64 prefix supplement](ZIP64-PASSIVE-PREFIX.md) qualifies prefix-inclusive
coordinates with fixed ZIP64 end records. The [relative supplement](RELATIVE-ZIP64-WIRE.md)
covers the uniformly prefix-relative form. True-split SFX,
signed or encrypted central directories, extra records
between regions, vendor trailing records, and automatic discovery await
separate qualification.

[PKWARE APPNOTE 6.3.10]: https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT
