# Passive ZIP64 with prefix-inclusive offsets

## Qualified profile

This extension covers a nonempty, unencrypted, single-disk ZIP whose offsets include an inert prefix. The fixed Version 1 ZIP64 end record is immediately followed by the ZIP64 locator and classic EOCD. The independently extracted member uses Deflate and a known size. Both fixtures contain a 193-byte synthetic MZ-shaped prefix and the same native Info-ZIP member. The local size sentinels are backed by the exact uncompressed and compressed sizes in extra field 0x0001. The central entry's member fields use their ordinary widths. The ZIP64 tail works with matching unsaturated classic fields and with all six classic mirrors masked. All represented values are small.

The format source is [PKWARE APPNOTE 6.3.10](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT), sections 4.3.14–16, 4.4.1 and 4.5.3. Existing classic prefix or volume validation supplies the candidate, metadata, path, codec and integrity rules.

## Wire contract

- One logical and physical ZIP disk. Enumerate classic terminal EOCD candidates whose comments end exactly at EOF. Use the existing bounded-candidate rules and reject two fully admissible interpretations. Preserve existing classic behavior when locator-looking bytes belong to a valid classic directory or inert prefix.
- The 20-byte locator immediately precedes the classic EOCD. Its disk is zero and its disk count is one. The locator's unsigned 64-bit offset is the actual source offset of the ZIP64 EOCD. Require it to equal the locator's position minus 56. This record has the ZIP64 signature and a size field of 44 (bytes after the size field). It has no extensible data sector.
- ZIP64 current and central-start disks are zero. Non-sentinel classic mirrors must equal their ZIP64 values. The physical central span is exactly the declared absolute central start and size, ending at the ZIP64 EOCD. The measured unmasked classic interpretation would point inside the footer and fails directory validation. An explicit ZIP64 sentinel still requires a valid ZIP64 tail.
- Central local-header offsets are absolute. Resolve these before sorting the local positions to check range, duplicates, overlap, and member framing. The first resolved local header determines the opaque prefix length. Check its configured limit even when the offset bias is zero. Keep member size and archive-level ending choices independent.
- Read passive prefix bytes only as part of the snapshotted source. Leave them uninterpreted. Apply the existing per-entry and aggregate bounds, decoded completion and declared CRC before reporting verified content or publishing extraction.

Both positive prefixed samples and the unprefixed control were tested and extracted directly with exit zero and exact plaintext by 7-Zip, Windows bsdtar and Info-ZIP. Python zipfile also verified exact bytes. Independent recalculation from the retained native segments reconstructed identical archive bytes.

| Fixture | Raw SHA-256 |
| --- | --- |
| `zip64-prefix/adjusted.zip` | `717b7edcbd302220a50ecfa44846b811c169e409579a36cfce4886214df46900` |
| `derived all-masked EOCD` | `6fcbf358bfb33174acdbfc926c43777227ae269918a303843341ee9ab93e4344` |

Both produce 327,680 bytes, CRC-32 35369a3d, and SHA-256 `4d4e56fe734681b891946a26bdee85d738ba2c2ac8c48d9ec4c6d7e149329aa1`.

## Controls and exclusions

| Profile | Measured result |
| --- | --- |
| All offsets relative to the embedded ZIP, including the locator | Python extracted exact bytes and Info-ZIP returned exact bytes with warning exit 1. 7-Zip rejected and Windows bsdtar emitted no exact member output. The all-masked variant has the same exact data outcomes. |
| Absolute central and member offsets, relative locator | The absolute model fails. 7-Zip rejected, Python did not decode, and Windows bsdtar emitted no exact member output. Info-ZIP recovered exact bytes with exit zero. |

The [relative ZIP64 supplement](RELATIVE-ZIP64-WIRE.md) describes the uniformly relative compatibility profile. Mixed coordinate modes, V2, archive decryption or central encryption, extensible ZIP64 end records in a prefix, empty prefixed ZIP64, SFX execution or discovery, and additional archive-record families remain outside the qualified profiles.

## Saturated classic counts

`zip64-prefix/count-mirrors.zip.gz` is a compressed test fixture holding
a 48-member ZIP. Python zipfile produced the unencrypted Deflate members
with a 30-byte first member name and maximum-size central comments on the
other 47 members. The 193-byte test prefix, fixed ZIP64 tail, and both
saturated classic count fields were inserted independently. The unwrapped
ZIP has SHA-256 `aa80df910de56def0e68182f46db22665dd097bd70d77f293e0311ac825aaa9a`.
7-Zip tested all 48 members and Python zipfile returned all 48 original
payloads. A classic-shaped probe can land on the second
central header at a 76-byte shift. Resolve the matching ZIP64 count before
applying the inventory limit. A classic archive with a genuine 65,535
count continues to use classic admission if a locator-shaped field in
an opaque comment does not yield a complete ZIP64 directory. The
over-limit control also contains a plausible first central header, so
it exercises the bounded directory span check before classic fallback.

## Replay

The [retained corpus](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZipVolumePrefix)
contains the original five Info-ZIP parts and the adjusted specimen. The replay
independently translates the native coordinates, reconstructs the adjusted and
all-masked forms, verifies their hashes, then checks the extracted bytes with the
four readers named above.

Run in WSL with the [pinned tools](EVIDENCE.md#producers-and-consumers) and an
absent output path under a Windows-visible scratch directory.

    python3 -B Build/Archives/ZipVolumePrefix/replay_zip64_prefix.py /scratch/new-output /path/to/7zz /path/to/unzip /mnt/c/Windows/System32/tar.exe

The [generated large-offset cases](ZIP64-SPLIT-SUPPLEMENT.md#generated-layouts) verify a 4,294,967,297-byte Stored member by CRC-32 and a later Deflate member by SHA-256. Deflate members of 4 GiB or more remain unqualified in this profile.
