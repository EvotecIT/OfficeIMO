# RAR5 AES-256 compressed split volume profile

This profile covers complete RAR5 volume sets supplied in order. It supports non-solid sets with public or encrypted headers and CRC-32 or BLAKE2sp integrity. It also supports public-header solid sets with CRC-32 integrity. All members are known-size regular files using RAR5 compression version 0, method 3, and encryption version 0. The independent wire brief has SHA-256 `dbb2f4a3c025a23dcc22d59ec27c99adb34a2523f44e77e44b96197cda4f5726`. [RARLAB format note](https://www.rarlab.com/technote.htm)

The [standalone AES profile](RAR5-AES-WIRE.md) supplies the password, KDF, CBC, checksum and padding rules. The [solid supplement](RAR5-AES-SOLID-WIRE.md) describes the separate lifetimes of the member cipher and the codec's solid history. The [existing RAR5 solid and volume contract](../../../Docs/officeimo.rar5-solid-split-specification.md) defines the logical member model, explicit volume order and continuation headers.

## Volume and data boundaries

- Every volume starts with the RAR5 signature. An encrypted-header set carries a plaintext type-4 encryption header immediately after the signature in every volume. The complete bounded record repeats the first volume's version, flags, exponent, salt and password verifier. Each subsequent header has its own IV and CBC span. Verify those headers before consuming their declared data.
- The main-header volume bits and index must match the supplied order. Solid mode is consistent across the set. Each nonfinal volume ends with its next-volume bit set, and the final one clears it. Continue a pending logical member in the first file header of the next volume. Reject absent, reversed or disagreeing volume metadata. Only primary file records and valid end records contribute to the supported envelope.
- The logical member's file name, unpacked length, coder, host and regular-file attributes match across its physical parts. Encryption parameters repeat exactly, including the original member IV, salt, exponent and verifier. Every member has one CRC-32 or BLAKE2sp field at each part. An observed native reader may ignore a contradictory repeated IV, but this profile rejects it.
- Read the physical data areas consecutively through one CBC transform. AES blocks and RAR packed blocks can cross the physical boundaries. Use the first part's IV and require the sum of ciphertext lengths to equal the decoded compressed extent rounded up to 16. A new logical member starts a new cipher. The codec's solid bit independently retains or resets decompression history.
- Validate a nonfinal physical part's CRC-32 or BLAKE2sp against exactly its raw ciphertext bytes. Its encryption flags are 1. A terminal part or an unsplit member verifies its ordinary or keyed check over the complete unpacked file, with flags 1 for encrypted headers and 3 for public headers. A successful interim checksum cannot replace terminal decode and integrity checks.
- Bound cumulative metadata, password work and decoded output with the existing options and selected-member staging. A selected continuation needs verified predecessor data even if the caller omits those predecessors from the output. Verify the complete selection before publishing it.

The profile covers ordinary file records and exact end extents. Encrypted-header solid volume sets, opaque records, archive comments or other services, trailers, SFX prefixes, mixed encrypted and clear members, stored split members, unsupported crypto flags and higher compression versions remain outside this profile.

## Native evidence

The four non-solid sets have four volumes each. They contain `a.bin` (split) and `c.bin` (regular). The six-volume public-header solid set contains `a.bin`, `b.bin` and `c.bin`. It covers a split starter and split continuation, followed by a one-part logical member. RARLAB RAR 7.23 on Linux produced the fixtures with `-m3 -md128k -v8192b -qo-`. Public headers use `-p`, encrypted headers use `-hp`, and the integrity type follows `-htc` or `-htb`. The non-solid sets use `-s=-`, and the solid set uses `-s=d`. The synthetic password is `Archive-fixture-2026`.

Both pinned UnRAR 7.23 and 7-Zip 26.06 returned all eleven selected members byte-exact from these five sets. Independent derivation, header checks and CBC processing confirmed the retained logical compressed byte sequences and all 22 physical volumes. The public CRC-32 set cuts the first ciphertext into 8,088, 8,087, 8,087 and 2,330 bytes. The assembled 26,592 bytes decrypt to a 26,590-byte logical compressed member and two alignment bytes. An independent replay checked 73 frozen hashes across the larger research matrix and reproduced the qualified wire observations with fresh native salts and IVs. Payload SHA-256s are in the [solid evidence](RAR5-AES-SOLID-WIRE.md#native-fixtures).

The negative fixtures below are single-volume replacements. The interim CRC control changes only the declared second part checksum and repairs the enclosing header CRC. The ciphertext control changes data bytes and repairs the declared first part CRC and header CRC. The key-metadata control changes a repeated successor IV and repairs its header CRC. The encrypted-header control changes the second volume's encrypted main-header IV with the type-4 verifier intact.

Exact copied bytes are in [IndependentRar5Encryption](../../../OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption). The repository names use decimal volume numbers without leading zeroes.

```text
2820902e19fd4230f166f5c1222dfb822b8b1a658fb40d0c4a38d292a3f808f1  data-crc-split.part1.rar
a32b27de1184ce87ae5a8c01623d7ab1906bcacbc4065e6ab28a54be838bca27  data-crc-split.part2.rar
9bbd0ad0a487e4a879d9a5d8a9c1d3a90b95dfda0474b3560e4542776dd14ebb  data-crc-split.part3.rar
851f18b3e780a82a1aba69f98a6be61d33f598be3964377b12c1db1c4f2ad4a3  data-crc-split.part4.rar
2d3333998a67ecef74ad42c25f343cf3e93efa2a2f4113bb57c8aa39d65f5c54  data-blake-split.part1.rar
2306cf8fd3d544677f916a53d6f056f7dd04902c6c4ec9c327e694967e26472c  data-blake-split.part2.rar
0b1123225f2c0c93cfd4f8382d1a83e1a4d371924b33beb32d1c4c1dc597539d  data-blake-split.part3.rar
d82fbb1b3b7db0d002b8b58e01803125896d865dd04b89ebc76be773334fd7cb  data-blake-split.part4.rar
5b2e7d7f095ddee8aeaab08e167615d9fdc484d5293f7d611743f6f3f3c0d6dc  headers-crc-split.part1.rar
56d368ad7e6e7eee7587bedda5ea0a54f2d77f4dbe1d6bf4056db867e92aea43  headers-crc-split.part2.rar
e226af29cd7e0f596094f52981d19b218bf5f856e775b7d0270bc81cbe7be5cc  headers-crc-split.part3.rar
2dd93366df97df206051d117ba65669beb4fe0ea5ec956ddf0270edc5574fa7e  headers-crc-split.part4.rar
c7006e7c709a70afd53e6fb6f8358100dcf25c0e2ae4899d213a2cfaad5969e8  headers-blake-split.part1.rar
d00b8179e7569c5fcb5b8ec7a30f8fc49647752ea010cf565ce41e5f99bbe0ee  headers-blake-split.part2.rar
1ece06835a65249a429bb90d78fac1066f702bb628190cf631a31690467f7e55  headers-blake-split.part3.rar
1770e2beb53e5d41c5765fd94d6ae6fddcb4213827ac569936315f67194d4b44  headers-blake-split.part4.rar
572d2ae8db563687ac5f69fc2fe4374edbc0e9fe4efe6b2d3434b7e2b8a15d0c  data-crc-solid-split.part1.rar
33259ec8960ac5550471d06b632588e6cfe59e4056494c415db3f6a45f46025a  data-crc-solid-split.part2.rar
8b887a62902974e2c7ec37a7e8ad6d4daf98d441ec7d0639481e365f2a45a630  data-crc-solid-split.part3.rar
f40cbbc27a9eb22d34b3dc46a24010098068c05a75f288414afe69519923aca7  data-crc-solid-split.part4.rar
8d20c0715b2a85433c7c1df3835c9391aafcf74c25a0fb96cc11b99141e2aadd  data-crc-solid-split.part5.rar
30b74ae7f2c5a6688537af387e00af8ac081886e65179d84b2cf02be627834d3  data-crc-solid-split.part6.rar
a5e191d3ccc98af3465aa11bcf94a0a01f804a2079544fc3fb70d63e3ce0854e  control-declared-intermediate-crc.part2.rar
52efeaf130e1c3995237d5e162b1a256f80748ed754580fc353bd8e2f6c52105  control-damaged-ciphertext-valid-part-crc.part1.rar
24ed325ccba01938d624721221008d8d9ad59e26dce92727b25af8e43accad14  control-disagreeing-continuation-iv.part2.rar
ac66623bc1f77842738480b1d670007d44cfde2ea8519254a371029e282aadf6  control-damaged-encrypted-successor-main-iv.part2.rar
```
