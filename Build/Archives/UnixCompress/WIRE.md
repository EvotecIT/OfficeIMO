# Unix compress read profile

Unix `compress` stores a byte stream as variable-width LZW codes. This brief
covers a single headered `.Z` stream, including a TAR byte stream wrapped by
the codec. The evidence comes from native producers, independent native
reader families, and explicitly authored codewords with known plaintext.
LZW terminology follows Terry Welch. The OpenBSD and IBM manuals describe
the initial width, adaptive width changes and block resets. Their manuals
leave the byte packing details to the measured controls below.
[Welch 1984](https://pages.cs.wisc.edu/~markhill/restricted/computer84_lzw.pdf) ·
[OpenBSD compress(1)](https://man.openbsd.org/man1/compress.1) ·
[IBM command reference](https://www.ibm.com/docs/en/SSLTBW_2.5.0/pdf/bpxa500_v2r5.pdf#page=176)

## Header

| Offset | Meaning |
| --- | --- |
| 0–1 | Bytes `1f 9d` identify a Unix compress stream. |
| 2, bits 0–4 | Maximum code width. The measured producer emits 9–16. |
| 2, bits 5–6 | Reserved. The measured producer emits zero. |
| 2, bit 7 | Block mode. A set bit assigns code 256 to CLEAR. |
| 3 to EOF | Packed codewords and the padding described below. |

The header has no checksum, stored size, name, timestamp, or end marker.
An empty original file from ncompress emits exactly three bytes,
`1f 9d 90`, and all four measured readers return an empty result.
A claimed `.Z` stream with a partial header is malformed.

The header-width sweep uses one literal across all 32 bitfield values.
Widths 9–16 succeeded on all four native readers. Widths 17–31 failed on
all four. Widths 0–8 accepted one literal on gzip, ncompress and
libarchive, and 7-Zip declined them. Reserved-bit probes produced an explicit gzip warning,
7-Zip and libarchive declined them, and ncompress returned the literal.
The proposed managed profile accepts widths 9–16, requires reserved bits
to be zero, and declines out-of-profile fields before dictionary allocation.

## Dictionary and emission

The initial code width is 9. Codes 0–255 represent their literal bytes.
The first available dictionary slot is 257 in block mode and 256 in
non-block mode. Non-block code 256 is an ordinary dictionary code;
`hand-non-block-equal-next.Z` verifies this with exact output `AAA`.

Start with no previous phrase. A first data code must be a literal.
For every subsequent data code:

1. Resolve a literal or an already defined dictionary phrase.
2. If the code equals the next available slot and that slot is within
   capacity, resolve the code as the previous phrase followed by the
   first byte of that phrase. This is the LZW missing-entry case.
3. Any other unresolved code is malformed.
4. Emit the current phrase. If the table has capacity and a previous
   phrase exists, assign the next slot to the previous phrase followed
   by the first byte of the current phrase. Advance the next-slot index.
5. The current phrase becomes the previous phrase.

The table contains at most `2^maxbits` code slots. Ordinary inserts
stop at the cap until a CLEAR resets the table. The `native-width16.Z`
fixture reaches the cap and continues beyond it. The two
`hand-*-equal-next.Z` fixtures, `hand-chain-growth.Z` and the invalid
first- and later-code controls prove the important dictionary cases.
The length of every expansion follows from its prefix chain.

## Packing and width changes

Bits are least-significant first within each code and each byte.
A width run is partitioned into groups of eight codes, each occupying
exactly `w` bytes for a code width `w`. Packing is continuous through
full groups of the same width.

Before the next code, if the next available slot equals `2^w` and
`w < maxbits`, advance to the next old-width group boundary and then
increase the width by one. The new width run begins at that boundary.
A boundary reached exactly is used as-is. The formula for the next
boundary after consuming `p` bits from the start of the current width
run is `roundUp(p, 8*w)`. Skipped bits are padding. They have no
dictionary meaning and may be nonzero.

The growth condition is evaluated for the next data to read. A stream
that ends after its last old-width code may end at ordinary byte
rounding or at the end of the fully padded old-width group. Neither
ending needs a code at the wider width. The non-block saturation EOF
fixture and the first 300 bytes of `hand-non-block-grow10-padding-ones.Z`
recover the same 257 bytes with ncompress, GNU gzip and 7-Zip. The
managed profile rejects an incomplete padding gap beyond ordinary byte
rounding and any incomplete new-width code after the full gap.

The first block-mode growth follows 256 codes, so the first 10-bit
code starts at file byte 291. Non-block growth follows 257 codes and
requires 63 padding bits, putting the first 10-bit code at byte 300.
The non-block 10- and 16-bit fixtures check both the boundary and
higher widths. Removing the first gap fails on ncompress, gzip, and
7-Zip. A meaningful nonzero skipped-padding control succeeds on
all three. The native block-mode corpus crosses every width from 9 to
16, and shows that a saturated table maintains its current wire width.

## CLEAR

In block mode, code 256 abandons the rest of the current eight-code
group at the **old** width. The next group begins at width 9 with the
dictionary reduced to literals, next available slot 257, and no
previous phrase. CLEAR emits no bytes. The next data code after reset
must be a literal.

`native-width10-clear.Z` and `native-width12-clear.Z` each contain
three producer-issued CLEARs and regrowth after every reset. Independent
gzip, 7-Zip and libarchive outputs match the originals byte for byte.
The traces show padding of 0, 10, 24, 40, 48, and 50 bits among those
resets. A direct 9-bit early CLEAR contains 45 padding bits.
Both the zero-filled and all-ones padding versions produce `ABCDCD`
in ncompress, gzip and 7-Zip. Libarchive 3.7.2 differs on these unusual
early CLEAR controls.
The proposed profile requires that CLEAR follow at least one data code
in the stream. It may follow a previous reset, as shown by the
consecutive-reset control. It requires the complete old-width reset
group in the source, including its padding. Complete padding followed
by EOF is accepted as an empty last reset interval.
Some native readers silently return the prior plaintext when reset
padding has been physically cut. Requiring complete reset padding
is a deliberate managed validation rule.

## Maxbits 9 saturation

The block-mode maxbits-9 witnesses ending before or exactly when the
table fills are independently qualified. The non-block saturation EOF
control declares maxbits 10. Beyond the maxbits-9 fill point there are
conflicting wire conventions.
The pinned ncompress producer continues emitting 9-bit codes after
slot 511 is filled. The measured ncompress, gzip, 7-Zip and libarchive
readers instead accept a synthetic header-9 stream whose code width
rises to 10 after the fill. The same readers reject the hand-authored
witness that keeps 9-bit packing.

The disagreement can also produce a success status and wrong bytes.
`native-width9-ambiguous.Z` is a real 294-byte ncompress output with
258 nine-bit codes and source plaintext ending in `00 02`. All four
readers report success and return plaintext ending in `00 01`, with
the same length as the original. In the proposed managed profile,
decline header-9 streams with a follow-on code after the table fills.
The header cannot identify a saturation convention. No dialect
selection or fallback is inferred from payload bytes.
[ncompress issue 5](https://github.com/vapier/ncompress/issues/5)

## EOF and malformed cases

EOF terminates a source; it is not represented by an explicit code.
A final incomplete group is normal. After the last full code, byte
rounding can leave 0–7 bits. The proposed profile ignores the values
of those bits, matching ncompress, gzip and libarchive. 7-Zip reports
an error on the all-ones final padding control after emitting its byte.
A remaining fragment of at least eight bits is beyond ordinary byte
rounding. The proposed managed profile treats it as an incomplete
code. The one-payload-byte control demonstrates the vendor difference:
7-Zip rejects it, while the other tools treat it as empty.

A shortened stream can be another valid stream. Removing the last
byte of the hand-authored `A B @` stream yields valid `AB` and
succeeds on all four readers. Plaintext checksums, guaranteed truncation
detection, concatenated streams, inherited file metadata and a
headerless historical format are outside this profile.

Unknown first data codes, references beyond the next available slot,
out-of-bound width/group movement, and missing required reset padding
are structural errors. Width limits, dictionary policy and the
maxbits-9 ambiguity can be reported separately from corruption.
Node-by-node phrase expansion must respect bounds even on
structurally invalid input.

## Managed integration contract

Use one codec for standalone `.Z` data and TAR payload decompression.
`native-ustar.tar.Z` is GNU ustar wrapped by ncompress. Its raw TAR
bytes match all four standalone checks. Windows bsdtar read the
wrapper directly and listed and extracted both original members in
order. GNU tar also listed and extracted both members from the exact
decoded TAR bytes. The two names are `intro.txt` and `nested/page.dat`.
Suffixes convey a name hint; the decoded TAR structure qualifies the
container. Existing TAR validation and path policies govern its members.

Bound the dictionary from the header before allocation. A table with
unsigned 16-bit prefix codes, byte suffixes and a one-byte-per-slot
expansion buffer uses four bytes per slot, at most 256 KiB for the
16-bit profile, plus small input/output buffering. Check whichever
actual history or allocation envelope the Archive option promises.
Every installed prefix points to an earlier code, so traversal can
bound its stack by the slot count and can reject forward links or
cycles. The missing-entry case must stay within the same bound.

Use the existing input snapshot, expansion, decompression work,
temporary staging and cancellation limits. Meter per-code overhead and
phrase expansion, including CLEAR and skipped alignment. A small input
can expand substantially through long phrase chains.
The codec itself proves structure only. It has no checksum to add to
an archive verification result. A TAR wrapper can add its existing
header/structure checks. Preserve existing staging and publication
semantics when a late malformed code, work limit, cancellation or TAR
validation failure occurs.

## Evidence map

| Rule | Primary retained evidence |
| --- | --- |
| Header and width bounds | `native-empty.Z`, `native-byte.Z`, every `hand-header-width-*.Z`, `hand-reserved-*.Z` and partial headers |
| Real block width growth and full dictionary | `native-width10.Z` through `native-width16.Z` |
| Padded width changes in non-block mode | `hand-non-block-grow10.Z`, `hand-non-block-grow10-padding-ones.Z`, `hand-non-block-grow16.Z`, no-gap and saturation EOF controls |
| Adaptive reset and fresh dictionary | Native width-10 and width-12 CLEAR streams, `hand-early-clear*.Z`, consecutive, initial and post-clear controls |
| Width-nine dialect safety | Before-fill, at-fill, over-fill and ambiguous ncompress fixtures, both hand-authored post-fill variants |
| EOF and exact output | Final padding, partial first code, indistinguishable truncation, phrase-chain and malformed code controls |
| Native TAR wrapper | `native-ustar.tar.Z`, its exact TAR bytes and both members' recorded hashes |

See [replay instructions](README.md) and
[observations](evidence/observations.json) for exact hashes,
per-reader outcomes and width/reset bit offsets.
