# ZIP Deflate64 envelope qualification

This packet covers read-only, unencrypted, single-disk ZIP entries using method 9. It includes ordinary local records, data descriptors, forced ZIP64 member sizes, exact extent and checksum controls, and a native producer. The raw compression grammar is already recorded separately. The replay treats those raw fixtures as opaque data. It only creates and inspects ZIP records and invokes command-line readers. [Raw Deflate64 packet](../SevenZipDeflate/README.md#deflate64-differences)

## ZIP wire rules

- The local and central method is 9. Read a raw Deflate64 stream within the compressed extent established by ZIP metadata. ZIP identity and CRC checks apply around the raw stream. Version needed is 21 for this feature alone, or at least 45 where ZIP64 member sizing requires it. This packet tests native version 21 and synthetic version 45 variants. [PKWARE APPNOTE §§4.3.7–4.3.9, 4.4.3, 4.4.5, 5.6](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT)
- General-purpose bits 1 and 2 have **the same meaning for methods 8 and 9**. The values masked by 0x0006 are 0x0000 normal, 0x0002 maximum, 0x0004 fast, and 0x0006 super-fast. They declare compression choices and do not change the decoder's mode. Both oracles decoded the same bytes under all four hint values for both methods. ZIP's bit 3 selects the data descriptor. Bit 11 selects UTF-8 filenames and comments. The unencrypted, ordinary-entry profile therefore admits mask 0x080E. The fixture with flags 0x080E combines both hint bits, bit 3, and a UTF-8 filename. Bit 4 is reserved for use with method 8 in the note, and is outside this method-9 profile. Patched data, encryption, masking, reserved flags and additional declared features stay outside the profile. The tools accepted several unsupported-flag samples without checking the declared extra feature. [PKWARE APPNOTE §4.4.4 and Appendix D](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT)
- ZIP CRC is reflected CRC-32/ISO-HDLC over the entire decoded member. The local and central identity and sizes, checked against any descriptor, bind the raw stream to that member. Require matching decoded size, CRC, and logical consumption of the compressed extent. A forward read window ending at its length cannot by itself prove consumption if the raw decoder prefetches. Preserve logical completion through BFINAL and EOB, including a zero-output stream, and verify before returning or publishing bytes. [PKWARE APPNOTE §§4.3.7–4.3.9, 4.3.12 and 4.4.7–4.4.9](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT) · [Raw completion evidence](../SevenZipDeflate/README.md#raw-deflate-grammar-and-completion)
- Both tools accept nonzero remaining bits of the final byte in the complete common-subset raw witness 73 04 FC. A whole appended byte or a second raw stream instead lies after the first stream's logical end. The six appended-byte controls include a zero, junk, or a second complete stream, each with and without a ZIP descriptor. 7-Zip fails all six. Info-ZIP produces the expected decoded bytes in each and reports success, which leaves it unsuitable as the sole exact-packed-extent oracle. It also reports success on the trimmed final-byte control that 7-Zip rejects. An encoded empty method-9 stream is accepted with and without a descriptor. Both readers reject the same method declaration with physically absent packed bytes, or when it declares zero expansion and actually encodes a literal. For a native empty input, 7zz emits method 0 with no packed payload. [Exactness and empty fixture results](oracles.tsv)

## Data descriptors

With bit 3, the descriptor starts immediately after the validated compressed extent and is byte aligned. The signature is optional. Its three values are reflected CRC-32, compressed size, and uncompressed size in that order. The CRC remains four bytes. The two sizes are eight bytes when ZIP64 sizing applies, and four otherwise. The hand-built fixtures use classic local CRC and size zero placeholders. For forced ZIP64 local sizes they use 0xFFFFFFFF size sentinels and a 0x0001 extra record with two zero uint64 placeholders. The committed central values establish the final sizes. In the ZIP64 extra record, the uncompressed size comes before the compressed size. In the descriptor the compressed size comes first. [PKWARE APPNOTE §§4.3.9.1–4.3.9.4 and 4.5.3](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT)

| Form | Positive proof | Descriptor bytes |
| --- | --- | --- |
| Classic, no signature | Both readers recover raw extension fixture ZZZZ | 12 |
| Classic, with signature | Both readers recover the same fixture | 16 |
| Forced ZIP64 sizes on a small entry, no signature | Six packed bytes expand to four, both sizes are uint64 | 20 |
| Forced ZIP64 sizes on a small entry, with signature | Same six packed bytes and four decoded bytes | 24 |
| Forced ZIP64 only in the local record | Version 45, local ZIP64 extra and ordinary central member sizes, signed uint64 descriptor | 24 |
| ZIP64 member and global ZIP64 EOCD/locator | Version 45, one small member, signed uint64 descriptor | 24 |

The 4-byte marker 50 4B 07 08 also has a legitimate interpretation as the first four bytes of an unsigned descriptor if the decoded CRC is 0x08074B50. The synthetic checksummed source for this control is 92,164 bytes and was packed with native 7zz method 9. Both oracles extracted the signed and unsigned envelopes. The signed form starts with two copies of those four bytes. The unsigned form starts with one. Disambiguate using the admitted layout and the three expected values. Do not decide presence from the first word alone. [Descriptor byte maps](layouts.json)

The descriptor bounds come from the validated member offsets and lengths. The reader need not discover a descriptor by scanning compressed bytes. A classic-coordinate fixture with an unexplained wider descriptor and an inverse forced-ZIP64 fixture with a too-narrow descriptor both happened to pass the tested tools. This qualification uses declared ZIP64 sizing to select width. A broader legacy-width exception belongs to an explicitly supported shared ZIP compatibility policy, separate from the raw decoder. No fixture here reaches a 32-bit physical file or offset limit.

## Native producer and independent confirmation

7-Zip 26.06 Linux generated five native method-9 ZIPs at levels 1, 3, 5, 7 and 9. Their local and central records show version 21, flags zero, method 9, and no descriptor. Info-ZIP UnZip 6.00 with USE_DEFLATE64 tested each archive and matched all 57,344 source bytes. The level-5 extent at ZIP offset 41 contains exactly 49,334 packed bytes. These bytes are byte-for-byte identical to the already qualified native 7z Deflate64 packed stream for this signal. The decoded CRC is 0xd8c6789b. The packed SHA-256 is 689bb06bb6a71f39d75c72bb4abdb22482b7d33122c6ffa9f402b97ac29de0d6. The decoded SHA-256 is 2e78f4b81c9a3c43934c1236360595aa74f07079176061636c6896763b11b047. The other native levels give different packed lengths, so never require a particular compressor to reproduce a packed hash for a general ZIP input. [Native evidence](native-evidence.json) · [7-Zip downloads](https://www.7-zip.org/download.html) · [Info-ZIP UnZip](https://infozip.sourceforge.net/UnZip.html)

The hand-built inputs use the exact prior raw bytes for Deflate64 code 285 at lengths 3 and 65,538, and the 32-entry dynamic distance fixture reaching 65,536. Both ZIP readers gave the expected bytes. Treat these as positive cases for selecting the Deflate64 mode from the ZIP method. The method-8 same-number hints are an envelope control. [Prior raw witness details](../SevenZipDeflate/README.md#deflate64-differences)

## Negative controls and product checks

| Control | Observed reader behavior and strict envelope rule |
| --- | --- |
| Raw zero byte, junk, or second stream after EOB | 7-Zip fails, Info-ZIP succeeds with exact expected output. Require logical end to meet the declared packed boundary. |
| Final packed byte omitted | 7-Zip fails and Info-ZIP succeeds in this specimen. Require final block termination inside the admitted extent. |
| Wrong decoded CRC in both headers | Both fail, even though their stdout contains the original bytes. |
| Too-small declared decoded size with correct prefix CRC | Both fail. Require the complete raw result and exact length. |
| Too-large declared decoded size | 7-Zip fails, Info-ZIP succeeds with only the original bytes. Require exact total. |
| Local/central flags, method, name, size, or CRC disagreements | The outcome varies by field and tool. The missing local bit 3 and differing local method/CRC both fail. Require agreement through the existing common ZIP envelope rules. |
| Descriptor CRC or sizes disagree with the central values | Both tools report success on the tested fields. Verify the descriptor's contents explicitly. |
| Missing or truncated descriptor with bit 3 | Info-ZIP reports failure and still emits the full byte sequence. 7-Zip reports success. Require the descriptor as declared. |
| ZIP64 size fields with a too-narrow descriptor | Both tools pass the tested record. Enforce the ZIP64 layout used for the qualified positive cases. |
| Unsupported bit 4, bit 5, or bit 15 declaration | Both tools pass the test payloads. Validate the admitted flags at inventory and read entry points. |

No Windows Explorer, password/encryption, SFX, split ZIP, multi-disk ZIP, larger-than-4-GiB entries, ZIP writing, or shipping OfficeIMO behavior is established by this packet.

## Replay

The packet contains 60 ZIPs, 31 positive cases, 249 command observations and
71 fixture hashes. First reproduce the raw witnesses with the [7z Deflate
replay](../SevenZipDeflate/README.md). On a native Linux filesystem such as
WSL ext4, set `raw_fixtures` to that replay's `fixtures/` directory and
`seven_zip` to the Linux x64 build of 7-Zip 26.06. The replay uses Info-ZIP
`unzip` 6.00 with `USE_DEFLATE64`. Copy `replay.py`, `verify.py` and
`SHA256SUMS` to a new scratch directory, keeping the manifest's LF line
endings. The replay sets mode `0777` on the temporary producer input inside
its private output directory to match the recorded ZIP attributes under
`umask 022` and `umask 077`.

```sh
python3 -B replay.py regenerated --prior "$raw_fixtures" --seven "$seven_zip"
python3 -B verify.py regenerated
cmp SHA256SUMS regenerated/SHA256SUMS
```

The replay writes the ZIP record layouts, oracle output and commands to its
output directory. The [retained record layouts](layouts.json), [oracle table](oracles.tsv)
and [fixture hashes](SHA256SUMS) record the qualified cases.
