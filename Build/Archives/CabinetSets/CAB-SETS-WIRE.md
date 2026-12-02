# CAB 1.3 cabinet-set wire specification

This profile reads a complete, explicitly ordered set of CAB volumes. It builds
one archive inventory and verifies selected logical folders through the existing
managed Store, MSZIP and CAB LZX decoders. It covers both cabinets linked between
independent folders and folders or members continuing across cabinets. It uses
[MS-CAB] sections 2.1–2.4 and 3.1, [MS-MCI] section 2, and the synthetic native
fixtures described in [REPLAY.md](REPLAY.md).

## The supplied sequence and volume headers

- Use the supplied sequence as the source of bytes. Each volume has its own CAB
  header, lengths and local offsets. Validate all records against the declared
  length of that cabinet using checked arithmetic. CAB 1.3 field values are
  little-endian. The format limit for a logical expanded folder is 0x7FFF8000
  bytes and the limit for a physical cabinet is 0x7FFFFFFF bytes. Apply lower
  caller limits as applicable.
- For a complete set, the first volume index is zero and each successive index
  increases by one. All have the same 16-bit set ID. A set's first volume has
  NEXT only, the middle volumes have PREV and NEXT, and the last volume has PREV
  only. A single ordinary cabinet has neither. Reject gaps, permutations,
  duplicates, incomplete prefixes, and extra volumes under this API.
- Header flags at byte 30 use bit 0 for PREV, bit 1 for NEXT, and bit 2 for
  RESERVE_PRESENT. Skip reserved flag bits as [MS-CAB] specifies. Read the
  optional reserve sizes and header reserve bytes before the optional links.
  PREV and NEXT each carry two bounded, NUL-terminated ASCII strings, the cabinet
  name and the associated media label. Both strings have at most 255 bytes
  before the terminator. Retain them as data if exposed. They never authorize a
  file open, directory scan, path combination, or network lookup.
- NEXT refers to the immediate successor. PREV can refer back to the cabinet
  where an incoming member first appears. It does not necessarily name the
  immediately preceding cabinet. In Store and LZX, volume 2 (zero-based) names
  volume 0 as PREV. In `bothfolders`, volume 2 names volume 1. The fixture
  `linked` has ordinary immediate links without a continued member.
- Caller paths can be renamed and stream inputs may lack physical names. The
  identity checks for the ordered-input API are the set ID, indices, endpoint
  flags and structural continuity. A stricter named-input API can match NEXT
  to a caller-supplied logical name and validate PREV as an earlier logical name.
  Keep named validation independent of filesystem paths and preserve the PREV
  back-reference rule. A separate automatic discovery policy is outside this scope.
- Parse each cabinet's header, folder and data reserve sizes independently so the
  offsets and per-record lengths remain correct. For the qualified profile require
  matching reserve sizes across the set, consistent with FDI's documented
  RESERVE_MISMATCH behavior. Opaque reserve bytes may differ. The fixtures
  qualify equal-size nonempty reserves and nonzero data reserve contents.

## Logical folders and members

- CFFOLDER describes a physical folder fragment. Its data offset and CFDATA
  count describe records in that volume, including partial records. A normal
  CFFILE folder index is local to its cabinet. Resolve all references within that
  cabinet's actual physical folder count.
- A CFFILE `iFolder=0xFFFD` is incoming in local folder 0. `0xFFFE` is
  outgoing in the last local folder. `0xFFFF` is both incoming and outgoing, so
  the first and last folder must be the same for that record. Incoming and
  outgoing roles need the matching header directions. At each seam, match the
  previous volume's outgoing last folder with the next volume's incoming first
  folder. Both sides must describe the continuation for the qualified profile.
  Compare the full compression word across matched fragments. Restart the
  decoder only for a new logical folder. PREV/NEXT flags alone join no folders.
- The middle volume can terminate one logical folder and start a different
  continuing folder. `bothfolders` has incoming `a.bin` in folder 0 and
  outgoing `b.bin` in folder 1. Treat both physical folder fragments independently
  even though the cabinet has both flags. The example `linked` has no special
  CFFILE indices at all.
- A continuation repeats the original CFFILE record with the full logical
  `cbFile`, logical-folder `uoffFolderStart` and name. These are not piece
  lengths or offsets local to the second volume. Volume-local folder id changes
  as above. Treat `0xFFFE` as a member origin, `0xFFFF` as a continuation of
  that same origin, and `0xFFFD` as its last occurrence. Ordinary records are
  always origins, even when their physical fragment is shared with a continuation.
- Match the outgoing and incoming subsequences one-for-one in authored folder
  order, by raw name bytes, full size and logical start, carrying original
  metadata. Compare date, time and attributes as a strict supported-profile
  validation, ignoring specified reserved attribute bits. No fixture established
  legitimate changes to these repeated fields. This is an application integrity
  policy for the selected profile, not a claim that FDI compares all fields:
  FDI accepted later-record name, size and offset changes while emitting exact
  original bytes. Reject ambiguous identities rather than guessing which file
  to publish. Do not deduplicate ordinary records globally by name or by range.
- Emit each logical member once, in source order of its originating record.
  `dense` repeats three records at one seam, even though `meta.bin` and
  `before.bin` lie wholly in the physical prefix of the first packed Store
  block. They still need that block completed and verified. Do not infer a
  record is independent by comparing its range to the number of packed bytes.
- Validate `start + size` against the completed logical folder's length. Count
  logical member bytes once, while retaining the limits on all physical
  records. Keep ordinary single-volume names, portable extraction rules, and
  file attributes consistent with the existing passive CAB contract. The CAB
  execute attribute is metadata and must never cause execution.

## Physical data records and logical decoder frames

- A CFDATA record consists of a 32-bit checksum, 16-bit `cbData`, 16-bit
  `cbUncomp`, the volume's data reserve field, and exactly `cbData` packed
  bytes. Advance by its validated physical extent. These records are contiguous
  within each fragment, beginning at its CFFOLDER offset. Do not read the
  continuation from another folder or beyond a cabinet's declared size.
- Normally one physical record forms one decoder frame. A record with
  `cbUncomp=0` is nonterminal. In this profile it must be the final data record
  of an outgoing folder fragment. Add its packed bytes to one bounded pending
  logical frame and continue at the first data record of the matching incoming
  physical folder in the next cabinet. Repeat for further nonterminal pieces,
  then take the total frame output length from the terminating record's
  positive `cbUncomp`. A pending frame at the end of the sequence is invalid.
- `zero_residual` contains a full 32,768-byte Store prefix followed by an empty
  physical residual with `cbUncomp=32768`. Accept an empty terminal payload
  if the assembled frame meets the ordinary codec checks. `aligned` continues
  a folder at a complete-frame boundary without any zero `cbUncomp` marker.
  Continue the folder's decoder state even when there is no pending frame.
- For the qualified path require positive physical payload on a nonterminal
  record. No fixture qualified a zero-length nonterminal record or a continued
  data folder fragment with no physical data records. Do not interpret either
  as an empty independent decoder frame. Ordinary empty files can use the
  established single-cabinet contract.
- Verify every encountered nonzero physical CFDATA checksum before using its
  bytes. Use separate CAB checksum reductions for the little-endian
  `cbData/cbUncomp` and reserve header bytes, and the packed bytes. XOR those
  reductions. In each reduction XOR the complete four-byte little-endian
  words. Reverse the remaining one to three bytes into the low bytes of the
  last word (equivalently interpret that short sequence as big-endian).
  A recorded zero means the producer omitted that checksum. Never carry a
  recorded checksum from one physical piece to another or apply it to the
  joined frame. A mutated reserve byte with the old checksum failed FDI,
  while recalculating it passed.
- A terminal logical frame expands to 1–32,768 bytes. Bound the total joined
  packed bytes with the existing decoder's frame admission checks before
  allocating or copying. Store requires the packed and expanded frame sizes
  to agree. MSZIP frames include the one CK signature at the start of the
  joined bytes and cap total packed size at 32,780 bytes [MS-MCI]. Maintain
  32 KiB of output history across successive MSZIP frames of the logical
  folder. The first terminal frame in volume 1 of `mszip` fails independent
  zlib without the prior history and reproduces exactly with it.
- Reuse the CAB LZX folder decoder, with continuous bitstream input, dictionary,
  frame/block state, absolute output offsets, and folder-level termination over
  the logical folder. The independently extracted LZX fixture uses compression
  word 0x0F03 (32 KiB) and crosses two physical data seams. A cabinet boundary
  does not add LZX padding or a new stream header. Do not introduce a different
  LZX variant or claim additional independently verified windows from this fixture.
- Count compressed payload as the sum of all physical piece lengths. Count
  expanded bytes and codec-frame charges once per terminal logical frame.
  If physical record/parsing charges exist, charge all physical records.
  Avoid eager joined-volume buffers. Hold at most one bounded joined decoder
  frame plus existing folder state and respect the aggregate input, expansion,
  work and staging limits. A plan derived from structure may remain passive.
  Copy, verify, extraction and staged selected reads must verify the complete
  selected logical folder before publishing verified output, with aggregation
  and cancellation following the owning archive API.

## Qualified and unresolved profiles

- Store, MSZIP and 32 KiB LZX with real two- and three-volume member continuation
  are supported by the evidence. The two-fragment-with-zero-residual case
  succeeds in FDI and cabextract. The clean frame seam succeeds in native FDI
  and failed in the tested cabextract version. Both shapes come from native
  MakeCab.
- One frame across three pieces is observed in `tiny`. Both segmentation and
  exact decoded content have an independent CAB oracle, cabextract, and the
  accumulated compressed/expanded sizes agree with [MS-CAB]. The tested FDI
  fails with MDI/decompression error 7. A managed implementation can support
  the documented accumulation without requiring Microsoft FDI interoperability
  for that unusual output. Additional codecs with three pieces in one frame
  have no fixture evidence here.
- The corpus uses conservative MakeCab-style continuation records. Cases with
  independently varying reserve widths, multiple origins sharing identical
  continuation identities at the same seam, orphan fragment records, vendor
  continuation conventions, partial or auto-discovered sets, SFX and embedded
  CAB sets in MSI are outside this profile. CAB Quantum and writing spanning
  cabinets require separate work.

[MS-CAB]: https://download.microsoft.com/download/4/D/A/4DA14F27-B4EF-4170-A6E6-5B1EF85B1BAA/%5BMS-CAB%5D.pdf
[MS-MCI]: https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-mci/3048c471-f739-4d30-bcb3-a962cfe84a69
