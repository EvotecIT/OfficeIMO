# RAR5 AES-256 encrypted comments, Quick Open, and volume endings

This profile extends the [compressed split profile](RAR5-AES-SPLIT-WIRE.md) for explicitly ordered, encrypted-header solid sets. Regular files use compression version 0, method 3, known unpacked sizes, AES-256 with password verification, and BLAKE2sp integrity on every physical part. The independently verified service and end wire brief has SHA-256 `8d0580549b169ed6e1a41770d31644d3465c7ca604e0cc956753cddb2021a753`. [RARLAB format note](https://www.rarlab.com/technote.htm)

The optional service records have independent encrypted headers and separate stored ciphertext. They use Unix host 1, zero attributes and compression, no split flags, and one version-0 encryption extra with flags 1. The declared packed and unpacked service lengths agree, are positive and are AES-block-aligned. Service salt and exponent agree with the verified archive header. The service spans count toward the metadata limit.

| Record | Placement | Admitted behavior |
| --- | --- | --- |
| CMT | Immediately after the first volume's main header | Common flags 3 and file flags 4. Verify the password, decrypt the complete declared stored span, and verify its ordinary CRC-32. Decode strict UTF-8 before the first NUL. The delimiter and up to fourteen opaque filler bytes participate in the CRC. Aligned text can use the entire span. |
| QO | After the volume's files and immediately before its end | Common flags 7 and file flags 0. Check the outer header and skip its bounded opaque data span. The cache's verifier has a checked digest and contains either the archive verifier or the observed eight-byte zero placeholder. The reader does not authenticate or decrypt this cache. Compare the main-header locator with the QO IV position reached by the sequential parser. The locator never selects a header, member or payload offset. |
| End | Last validated primary record of each volume | Check the complete frame, header CRC, zero data extent and ordered-set flags. Exact EOF is valid. Exactly 18 zero octets to EOF are also valid after a nonfinal end immediately preceded by admitted QO. These bytes are outside all AES, compression and checksum spans. |

An invalid stored comment fails archive admission before names or selected bytes are published. The comment is available through `ArchiveReader.InspectRar5Volumes(...).Comment`. File extraction uses primary file headers and preserves solid history across service and physical volume boundaries. Other service types, mixed clear and encrypted records, alternate service placements, prefixed sets, and unqualified tails remain outside this profile.

## Native evidence

RARLAB RAR 7.23 produced six sets containing 34 physical volumes. Both pinned UnRAR 7.23 and 7-Zip 26.06 returned all 18 selected files byte-exact. Independent CBC processing reproduced the same logical packed bytes, comments and verified physical end positions. The replay verified 100 frozen hashes before regenerating all 34 protected volumes and matching the observed behavior with new ciphertext.

- CMT-only files cover a 44-byte LF-terminated ASCII comment with a 48-byte encrypted span, and a 32-byte aligned Unicode comment without a NUL delimiter.
- The combined case has 28 UTF-8 bytes, a delimiter and three nonzero filler bytes in a 32-byte span. Verification covers the filler even though text presentation stops at the delimiter.
- QO-only files cover native volume sizes of 8,192, 8,193 and 12,289 bytes. A native control replaces the first ciphertext block in each opaque cache, with unchanged primary files. A separate control removes an 18-byte tail, leaving the verified end exactly at EOF.
- Controls retain verified primary framing while changing a tail to 17 bytes, 19 bytes, 18 bytes with a nonzero octet, 18 zero bytes after a final end, or 18 zero bytes without QO. Additional controls corrupt the actual encrypted nonfinal end header or its extent, and corrupt an otherwise intact archive's CMT ciphertext.

Additional guard controls exercise the service profile boundary. RARLAB 7.23 produced CRC-32 sets using the same inputs, solid and volume options, and respectively CMT only or QO only. UnRAR returned all three files byte-exact from both complete sets. The first volume from each demonstrates the CRC guard before QO or after CMT. A separate control increments the valid first volume's QO locator by one, recomputes the main header CRC and re-encrypts the original header span. Independent parsing confirmed that all later primary records and file bytes were preserved.

The fixtures use synthetic data and the password `Archive-fixture-2026`. Regular file SHA-256s are in the [solid evidence](RAR5-AES-SOLID-WIRE.md#native-fixtures). The copied inputs in [IndependentRar5Encryption](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption) use decimal volume numbers without leading zeroes. A control file replaces the matching numbered volume in its positive set. The all-cache control supplies a full replacement set.

```text
7b1e2a28e7280d84a5f9551b8d05221955d937346c209d9e67680e141660e928  service-cmt-and-qo-unicode.part1.rar
07d44319e081e988aeef081b691d9ccd1968248ee02b4ffa488f7904e0521826  service-cmt-and-qo-unicode.part2.rar
8b480aeea05becbe0d94a3781d7b4a1622f68ce7b4a986e4b210159cc523396e  service-cmt-and-qo-unicode.part3.rar
ee916a2858e6dee4c22733473c7e6e34d2007d5a9e2b9475d9c67d11d29b9666  service-cmt-and-qo-unicode.part4.rar
eace67011ebb2ba5186133ffa8cc72fe99826a80ac1bb33c80512cf3dca7a62d  service-cmt-and-qo-unicode.part5.rar
9f4a91900169aa6b7b0333ed8c8cf03553a5cd54065f9b8e7cf810a42570b454  service-cmt-and-qo-unicode.part6.rar
fed333f4f35f84b861c1e54a978601c45827bd26e937cc11cab06fe1c47d0f17  service-cmt-only-aligned-unicode.part1.rar
a51c7356d26a0974399e1e38593cd64f32e2d2805961a5bcfea85df6f774a039  service-cmt-only-aligned-unicode.part2.rar
23fc8232129b30600e93173cca3de8dba3f8ca2a4c52e25de3b40f7ba9ff380d  service-cmt-only-aligned-unicode.part3.rar
2d09f2969eb757fd80095989200c94220d4ecc429a138ca9cc4a3f649592fde2  service-cmt-only-aligned-unicode.part4.rar
554f50fcd7767d8491ceb0c63c5650f55dce3a2cb85a14d754b72f156e6d96fe  service-cmt-only-aligned-unicode.part5.rar
cc1f056ca20a65cd2cac33cd8beadee76cc1585acaab51da93da9af0471c5b40  service-cmt-only-aligned-unicode.part6.rar
06bda73ec58c1d4b59052239cfda1d0348a1070fe4c5077700243911688ebb42  service-cmt-only-ascii.part1.rar
8785d47c8fc50b0e91d2ab45638ea972ce401930310330db84c9a98cc0d77b1e  service-cmt-only-ascii.part2.rar
e5d7acb43656579b26af84ef08333db9229441064352f2a665b44916d6c7b958  service-cmt-only-ascii.part3.rar
a1864988d83c390c50fb8eebdbdb0779b2e2a25f99e7695665d5e0d1da1ff822  service-cmt-only-ascii.part4.rar
acbe86fd995b4b3f8c8060be1011e308fcaffde9a55f94c3a1f6e1bf745bf821  service-cmt-only-ascii.part5.rar
fdde4f2af05e39afd79d3ce2dc3fd667cfc3f546e3fb3e47793fe0decf6ad9b1  service-cmt-only-ascii.part6.rar
b51e34548c70dfc5901bb7af3362b9d7ba9392083159090f45dcd3e77fd1ad81  service-qo-only-12289.part1.rar
ec42e0c12d1e0b20a74fd88fdbd182d96136084d9acf7efca47e792b57d7be68  service-qo-only-12289.part2.rar
ed158a55e8dd3219d80e08db4cb08a9fe37c292826eb850112cf3ead0d320dee  service-qo-only-12289.part3.rar
3b8ae504e3e3daad1b813946132fbc3d00938c9026174580b48e32cccb18a57b  service-qo-only-12289.part4.rar
9b7a0c9a63656ad76f1760998ec5f0ac5c321dcccf6d678a40d0d9adde410077  service-qo-only-8192.part1.rar
e8adc559df303386adedb66ebb98b3447fe37b3d4b537872fd6534c3a68fad25  service-qo-only-8192.part2.rar
f9e4d4d2148e02fdab232a6098fa6dba6b78ca399ed2e4a4003bac587a7dbb57  service-qo-only-8192.part3.rar
297552c4d46c5659f32f02dba8f8fe381e6b3b4bb10afb9a18128f13eaf5b6e2  service-qo-only-8192.part4.rar
9ac258b14d79b0af32414c763b1ac6b0be046784b6828b7c6b29cd6f511d1d50  service-qo-only-8192.part5.rar
64cf823b2a88c02c53f3d18c9b9477a21723b31e4c7c2dd215752080e35a4488  service-qo-only-8192.part6.rar
de262b87a5eeac1d1e7530595284ddd91a3b32cc81445549d1ad1176a7ff18c5  service-qo-only-8193.part1.rar
7fe0f7ab5f1c8c0b9586be2acf8ff21165d888c5cd5c63773918d800093bd894  service-qo-only-8193.part2.rar
061129db0ee957b6cc112830dbbae6cd0e18db54ed1a25ee31089f34fa7c1abb  service-qo-only-8193.part3.rar
d5dbd087f366add4d8562526ae4b5395aaaf091cdbec1e1cde575a265b784c08  service-qo-only-8193.part4.rar
4d26c3932668fbbbfdbc50345a775e4f1e8fb0f440014770f58638eebafd7e21  service-qo-only-8193.part5.rar
8fca93315da2f90609583efbf8f8df50b19f085bfb76eaa9dbeb3582fcb81618  service-qo-only-8193.part6.rar
b2622cf4370425f808e8463385b7ede42d0cc0126a20c85167ba7fe4a0ab0f0c  service-control-comment-payload-damaged.part1.rar
77f4458e1c45d2553f0bfa7ef6feb6dd1c18e5adb8cbb0cf980d66e85854bbe5  service-control-every-qo-payload-damaged.part1.rar
ab61f9fd820bfee0161c33c00f45184b08254d56bd04b4d46ab35278d3abdcab  service-control-every-qo-payload-damaged.part2.rar
d96a3db621d0d8875b27df2273e02fbcc7d9c4944ca48ff5f2c8ac26036ff1bf  service-control-every-qo-payload-damaged.part3.rar
030537e227cc9f7f9f700d58c6ea31df45caad65f36856fc62a25095a9cbbb75  service-control-every-qo-payload-damaged.part4.rar
b5893bf3c4a9622aa87df1291bc6679c6412ffaa3ffe909f94847085e0505cb2  service-control-every-qo-payload-damaged.part5.rar
cbbdc9c9fb1f3b0097a77292362b6ff7b1681aaff3c511bebfa0bebd618aaae9  service-control-every-qo-payload-damaged.part6.rar
5f35559d3fe0c3d6399dc93560bb9a3c7d4ebc84fd7fa45ab4bcd3f28b9086ab  service-control-final-tail-18-zero.part6.rar
274152915184e19a44669c45bb6b28f28b5a67b102ab99d32bec2a9a3ec750d5  service-control-no-qo-tail-18-zero.part1.rar
5a4f00ad8ac4f8421513889d2c87267b9c594135fc02f328833a7b94c8de5a38  service-control-nonfinal-end-bad-crc.part1.rar
a938480bba3fd9d9522eb81d3f4bd5500af826ba203aa804ebc445f81eb46397  service-control-nonfinal-end-truncated.part1.rar
39ac51185829f1f9af05ca7e8bf07b18778125429bc57a746e0194f1e1d00ff6  service-control-qo-tail-17-zero.part1.rar
ab2896eeda0fba4fbe88534945dbf5c5bc298069345d33d68205f768621a073f  service-control-qo-tail-18-nonzero.part1.rar
b4a49a886929703907aecb641b86eb236cea6cf93db58b69a856721e3e0d9298  service-control-qo-tail-19-zero.part1.rar
effd5f7ab58bc985bc9c0f225bf027af38e5750ab829cb718d3472e7bf2188a1  service-control-qo-tail-removed.part1.rar
46d93db3318b9b8e8bf26d932522258c1976b508376c8507b3d01f68897c93ab  service-control-qo-locator-mismatch.part1.rar
b3bd35f51762cb4f7652769a1c5b69084bbf7f2b3627874cfcc170e2e06ffe9a  service-control-crc-cmt.part1.rar
ffa057c9c0230746298c682bdb14d32b1becc0e21d921def014f59a96b7dbf87  service-control-crc-qo.part1.rar
```
