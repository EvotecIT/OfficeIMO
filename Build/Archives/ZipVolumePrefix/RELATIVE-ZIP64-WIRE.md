# Passive ZIP64 with uniformly prefix-relative offsets

## Qualified compatibility scope

This slice covers nonempty, unencrypted, single-disk ZIP with a fixed Version 1 ZIP64 ending. The locator, ZIP64 central offset and member offsets all use the original embedded ZIP coordinate origin. The measured inputs use known-size Deflate without descriptors. Local ZIP64 extras fill both size sentinels. Ordinary central member sizes match. The two fixture families contain either one or two members, with matching or fully masked classic mirrors. Each prefix is synthetic inert data.

CPython 3.12.3 reads all four ordinary relative profiles with the exact member names and decoded bytes. Info-ZIP produces the same bytes with exit 1 after reporting the displaced ZIP64 record and prepended-byte warning. 7-Zip, Microsoft .NET ZIP, OpenJDK ZIP and Windows and Linux libarchive failed to extract the retained relative fixtures. This evidence establishes an opt-in compatibility profile with limited reader interoperability. [PKWARE APPNOTE 6.3.10](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT)

## Wire contract

- Retain the owning scanner's terminal-comment, full directory, bounds, integrity and shared metadata validation. Reject more than one wholly valid interpretation, including across different terminal-length EOCD candidates. A competing candidate above the entry limit receives a bounded central-header walk without admitting entries. An impossible directory span is discarded. A structurally plausible over-limit directory still returns the limit failure.
- The 20-byte locator immediately precedes the classic EOCD. The physical ZIP64 EOCD starts 56 bytes before the locator. Check its signature and size value 44. The locator names disk zero and one total disk. The ZIP64 EOCD names disk zero and central-start disk zero. Compare ordinary classic mirrors with the corresponding ZIP64 values in their stored coordinate system.
- Let Z be the physical ZIP64 EOCD start and L be the unsigned locator offset. Require L no greater than Z and derive bias B = Z - L. For this fixed envelope, B is unique. Zero is the absolute coordinate model. A positive B requires the explicit prefix option and must fit its bound. An unshifted locator address supplies no alternate ZIP64 record.
- Given size S and stored central offset C, require S no greater than Z and C no greater than Z - S. Require (Z - S) - C = B. Parse the complete central span. Resolve every local-header offset by adding the same B under checked bounds. Verify names, flags, methods, sizes and each nonoverlapping member range.
- For positive B, require the earliest local header to be physically at B. Zero B can still have an absolute prefix-inclusive first local offset greater than zero. In either form that actual physical prefix must fit the configured limit. A single fixed ZIP64 ending determines only one B. Absolute and relative endings can compete only when separate valid interpretations exist.
- Verify compressed completion, decoded size and CRC before reporting verified content or publishing extraction. Snapshot prefix bytes as inert input without executing them.

## Controls and exclusions

| Sample | Independent structural result |
| --- | --- |
| Relative ordinary and fully masked archives from both families | One relative interpretation with B = 193. Prefix limit 193 accepts and 192 refuses. Both independent readers form the exact member bytes. |
| Absolute controls with the same data | One absolute interpretation with B = 0. Measure the physical prefix. |
| Mixed locator, central or member offsets | The tested forms fail the shared-bias rule. Some tools still recover bytes. |
| Offsets counting four bytes of the prefix | The earliest local header is later than B and the interpretation fails. |
| Invalid nested locator inside the outer EOCD comment | One relative interpretation remains. This is a structural control. |
| Distinct valid relative and absolute terminal EOCDs | Both interpretations validate independently. Reject the ambiguity. Python, Info-ZIP and libarchive recovered only the nested absolute member. |
| ZIP64-shaped decoy at the unshifted locator address | Read the unique fixed ending. This is a structural control with no native compatibility claim for this decoy. |

Relative ZIP64 spanning or byte-sliced layouts, V2, extension sectors, descriptors in this combined profile, encrypted records, unknown sizes, empty ZIP64 prefixes, and arbitrary non-ZIP gaps remain unqualified.

## Retained fixtures

The [retained corpus](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZipVolumePrefix)
contains the two-member relative cases and the mixed, partial-prefix and
terminal-ending controls under `zip64-relative`. The two positives use native
Windows bsdtar Deflate bytes for `audit-member.txt` and independently produced
raw zlib output for `second.txt`. A separate parse verified both terminal
directories of the ambiguous specimen.

With pinned Python 3.12.3, `ZipFile.testzip()` and `ZipFile.read()` verify
the positive cases. With pinned Info-ZIP, `unzip -t` verifies both members
after reporting the displaced ending, and `unzip -p` emits each exact
payload with exit 1. The expected member SHA-256 values are
`a931fe45a0ce4b9393bb6b45ad4a9f539c55e39e599cbf98ae028f75181cc8bf` for
`audit-member.txt` and
`ee73f73dd71a16b36cbf2dcbaf473caa8689cbe236f34cb39e133cb09f0fd44a` for
`second.txt`. The positive, masking and control archive hashes are recorded
in the corpus manifest.

The [generated large-offset cases](ZIP64-SPLIT-SUPPLEMENT.md#generated-layouts) verify a 4,294,967,297-byte Stored member by CRC-32 and a later Deflate member by SHA-256. Deflate members of 4 GiB or more remain unqualified in this profile.
