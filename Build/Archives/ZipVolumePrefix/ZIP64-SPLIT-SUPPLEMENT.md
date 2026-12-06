# ZIP64 and descriptor additions for ordered true split volumes

The fixtures retain native Info-ZIP compressed bytes. The changed records and disk boundaries are explicitly authored. 7-Zip tests and extracts each positive as a true split archive. An independent observer checks the records, Deflate completion, expanded bytes and CRC. The standard single-member cases also have separately translated one-disk controls that extract exact bytes with Windows bsdtar, Info-ZIP and Python zipfile.

Use [PKWARE APPNOTE 6.3.10](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT), sections 4.3.9, 4.3.14–16, 4.4.1, 4.5.3 and 8. Retain the existing volume/address, boundary, exact counts, metadata and member rules.

## Small represented archive-tail masks

The tested archive has five ordered physical disks. The fixed ZIP64 EOCD, locator and classic EOCD are consecutive on the final disk. The ZIP64 tail starts at the same disk-local position as the native baseline. The new case sets all six legacy disk, count, size and offset mirror fields to their all-ones sentinels. Use the extended values to establish the physical disks and exact counts. A non-sentinel classic field still has to agree. The small archive demonstrates replacement encoding, including a masked current disk, with all represented values small.

ZIP64 EOCD starting on a prior disk, a ZIP64 EOCD crossing a true disk seam, and a split classic EOCD or locator remain unqualified. Existing prior-disk and crossing EOCD controls are already on record and declined by the available native readers. APPNOTE requires the locator and classic EOCD to reside on the same physical disk.

## ZIP64 member disk and offset substitutions

Substitute only the all-ones fields. Read central extra 0x0001 values in APPNOTE order: unsigned uncompressed size (8), compressed size (8), relative local offset (8), starting disk (4). A masked local offset remains relative to the resolved start disk. Reject missing or truncated replacements, disk IDs outside the ordered set, and offsets outside their disk. Verify a complete local header against the corresponding central record. Existing record-header seam limitations still apply.

The direct tools checked offset-only, start-disk-only and combined substitutions for disk zero, and a second case using both substitutions for the native later member on **disk 4**. That second case uses a classic archive tail, demonstrating that member-level ZIP64 is independent. A control sets the substituted disk to zero but preserves the late member's offset. The full archive test and late-member extraction fail. The unaffected first member still recovers. All replacement quantities represent small values.

## Data descriptor seams

Unchanged native Deflate payload crosses several disks. Each authored descriptor begins on disk 3 and ends on disk 4, cut eight bytes after descriptor start. The new layouts are unsigned classic (12 bytes), signed ZIP64 (24) and unsigned ZIP64 (20). The existing signed classic positive is the separate 16-byte reference. Width is driven by the member layout. The ZIP64 forms carry both local size sentinels and a ZIP64 local pair of zero placeholders, plus both central size sentinels backed by the exact uncompressed and compressed values. Classic has neither. The end record remains classic in each descriptor example, regardless of descriptor width.

The descriptor starts exactly at the bounded compressed payload's end. Validate CRC, compressed and expanded sizes, and the permitted next-record boundary. Treat the optional signature as an encoding choice. Require exactly one matching interpretation under the owning member reader. A seam between descriptor bytes creates no additional record. The local header stays entirely within one physical disk. The tested shapes leave other ZIP64 size-sentinel mixes, padded descriptor gaps, actual sizes beyond 4 GiB, and CRC-equals-signature on a true seam unqualified.

## Version 1 extensible sector framing

One authored V1 Version Needed 4.5 sample places a nine-byte extensible sector after the fixed fields and before the locator. It has a two-byte tag 0xffee, four-byte length 3, and three opaque bytes. The ZIP64 record size becomes 53. Existing central placement and locator target are unchanged. The direct 7-Zip check and normalized readers extract the exact member. A control claims four payload bytes inside the same nine-byte sector. The independent sector validator rejects it, although 7-Zip extracts the member. A successful vendor extraction therefore proves content recovery only.

These experiments measure one opaque bounded V1 sector. APPNOTE section 4.4.27 reserves its meaning for PKWARE. Arbitrary vendor tags, extensions that select a compressed or encrypted directory, Version 2, and an extension parser accepting surplus bytes remain unqualified. For a future extensible-sector slice, require complete six-byte subrecord headers and exact in-range lengths with no unclaimed sector bytes under the existing metadata budget.

## Retained fixtures

The [test corpus](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZipVolumePrefix)
reuses byte-identical physical parts from existing specimens.

| Replacements under `zip64-split` | Physical parts to retain |
| --- | --- |
| `tail-masked.zip`, `member-offset.zip`, `member-disk.zip` or `member-offset-and-disk.zip` | `native-stream/stream.z01` through `.z04` |
| `later-member.zip` or `later-wrong-disk.zip` | `native-classic/classic.z01` through `.z04` |
| `descriptor-32.z04` and `descriptor-32.zip` | `descriptor-cross/paused.z01` through `.z03` |
| `descriptor-64-signed.z04` and `.zip`, or `descriptor-64-unsigned.z04` and `.zip` | `zip64-split/descriptor-64.z01` through `.z03` |

For each case, copy the five parts to a scratch directory with a common stem
such as `test.z01` through `test.zip`. Run pinned 7-Zip
`7zz t test.zip` and `7zz x -so test.zip` there. For the later-member
case, pass `large.bin` and `late.bin` separately to the extract command
to verify both members independently.
The larger payload is 327,680 bytes with CRC-32 35369a3d and SHA-256
`4d4e56fe734681b891946a26bdee85d738ba2c2ac8c48d9ec4c6d7e149329aa1`.
The late payload is 6,642 bytes with SHA-256
`25534ec8163182716fd13aa5d729ec9caa21f6a9aff3e79b7adbde89f6d52a51`.
The wrong-disk control fails the complete test. For the new descriptor shapes,
the independent observer also checked the eight-byte first fragment, exact
descriptor width, central start, Deflate completion and member CRC.
