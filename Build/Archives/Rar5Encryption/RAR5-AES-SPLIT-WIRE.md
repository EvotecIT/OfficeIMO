# RAR5 AES-256 compressed split volume profile

This profile covers complete RAR5 volume sets supplied in order. Solid and non-solid sets support public or encrypted headers and CRC-32 or BLAKE2sp integrity. All members are known-size regular files using RAR5 compression version 0, method 3, and encryption version 0. The split wire brief has SHA-256 `dbb2f4a3c025a23dcc22d59ec27c99adb34a2523f44e77e44b96197cda4f5726`. The service-free solid split supplement has SHA-256 `91b76fff20ccb15d463a1f769776a3dee21acfc191a36b700d708c5a56786ffd`. [RARLAB format note](https://www.rarlab.com/technote.htm)

The [standalone AES profile](RAR5-AES-WIRE.md) supplies the password, KDF, CBC, checksum and padding rules. The [solid supplement](RAR5-AES-SOLID-WIRE.md) describes the separate lifetimes of the member cipher and the codec's solid history. The [existing RAR5 solid and volume contract](../../../Docs/officeimo.rar5-solid-split-specification.md) defines the logical member model, explicit volume order and continuation headers.

## Volume and data boundaries

- Every volume starts with the RAR5 signature. An encrypted-header set carries a plaintext type-4 encryption header immediately after the signature in every volume. The complete bounded record repeats the first volume's version, flags, exponent, salt and password verifier. The reader charges one header key derivation per open and reuses the keys only after validating each repeated record. Each subsequent header has its own IV and CBC span. Verify those headers before consuming their declared data.
- The main-header volume bits and index must match the supplied order. Solid mode is consistent across the set. Each nonfinal volume ends with its next-volume bit set, and the final one clears it. Continue a pending logical member in the first file header of the next volume. Reject absent, reversed or disagreeing volume metadata. Only primary file records and valid end records contribute to the supported envelope.
- The logical member's file name, unpacked length, coder, host and regular-file attributes match across its physical parts. Encryption parameters repeat exactly, including the original member IV, salt, exponent and verifier. Every member has one CRC-32 or BLAKE2sp field at each part. An observed native reader may ignore a contradictory repeated IV, but this profile rejects it.
- Read the physical data areas consecutively through one CBC transform. AES blocks and RAR packed blocks can cross the physical boundaries. Use the first part's IV and require the sum of ciphertext lengths to equal the decoded compressed extent rounded up to 16. A new logical member starts a new cipher. The codec's solid bit independently retains or resets decompression history.
- Validate a nonfinal physical part's CRC-32 or BLAKE2sp against exactly its raw ciphertext bytes. Its encryption flags are 1. A terminal part or an unsplit member verifies its ordinary or keyed check over the complete unpacked file, with flags 1 for encrypted headers and 3 for public headers. A successful interim checksum cannot replace terminal decode and integrity checks.
- Bound cumulative metadata, password work and decoded output with the existing options and selected-member staging. A selected continuation needs verified predecessor data even if the caller omits those predecessors from the output. Verify the complete selection before publishing it.

The service-free profile covers ordinary file records and exact end extents. A separate profile covers [encrypted service records and exact end padding](RAR5-AES-SERVICE-END-WIRE.md). Opaque records, archive comments or other services, trailers, SFX prefixes, mixed encrypted and clear members, stored split members, unsupported crypto flags and higher compression versions remain outside this profile.

## Native evidence

The four non-solid sets have four volumes each. They contain `a.bin` (split) and `c.bin` (regular). The six-volume solid sets contain `a.bin`, `b.bin` and `c.bin`. They cover a split starter and split continuation, followed by an unsplit continuation. RARLAB RAR 7.23 on Linux produced the fixtures with `-m3 -md128k -v8192b -qo-`. Public headers use `-p`, encrypted headers use `-hp`, and the integrity type follows `-htc` or `-htb`. The non-solid sets use `-s=-`, and the solid set uses `-s=d`. The synthetic password is `Archive-fixture-2026`.

Both pinned UnRAR 7.23 and 7-Zip 26.06 returned all eleven selected members byte-exact in the initial four non-solid sets and one public-header CRC-32 solid set. Independent derivation, header checks and CBC processing confirmed their retained logical compressed byte sequences and all 22 physical volumes. The public CRC-32 set cuts the first ciphertext into 8,088, 8,087, 8,087 and 2,330 bytes. The assembled 26,592 bytes decrypt to a 26,590-byte logical compressed member and two alignment bytes. An independent replay checked 73 frozen hashes across the larger research matrix and reproduced the qualified wire observations with fresh native salts and IVs. Payload SHA-256s are in the [solid evidence](RAR5-AES-SOLID-WIRE.md#native-fixtures).

The service-free supplement verifies all four header and integrity combinations for solid sets. Both native readers returned all 12 payloads byte-exact, and independent derivation reproduced both the packed frames and the ciphertext checksum domains. The fresh replay checked 34 frozen hashes and reproduced the normalized results after regenerating all 24 encrypted volumes. The three newly retained six-volume sets are listed below. The earlier public-header CRC-32 fixture continues to provide managed coverage for that combination.

The negative fixtures below are single-volume replacements. The interim CRC control changes only the declared second part checksum and repairs the enclosing header CRC. The ciphertext control changes data bytes and repairs the declared first part CRC and header CRC. The key-metadata control changes a repeated successor IV and repairs its header CRC. The encrypted-header control changes the second volume's encrypted main-header IV with the type-4 verifier intact.

Exact copied bytes are in [IndependentRar5Encryption](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption). The repository names use decimal volume numbers without leading zeroes.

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
0a2b803e93ac754e06da75419f01214f8e55353eabc4f30a6f7b1792a8dd387a  data-blake-solid-split.part1.rar
82e98efc1828915a47dbba6542eac0b03263afe37c438fddf7ecbf6be1bf6867  data-blake-solid-split.part2.rar
c906f81075c562e231b150b61040eb4e0d68e6bca4777592e928e7b244684d67  data-blake-solid-split.part3.rar
8ef1f98fc1ee9ace25bbc5b30f544efe6322e7e7fb2d882d4276bd7dd8e1cd32  data-blake-solid-split.part4.rar
1e886766dd0c2a1cab1e37a4555a640b9bd701fc46e6477323a00a76f275b134  data-blake-solid-split.part5.rar
8493177312cf3ebfb25fe209d72fa62c3bb3cd620d05b1e3f1117d43f7f3fe10  data-blake-solid-split.part6.rar
363b8675c72ecd6fc52abea7dc3e35a739b5b036986f2b7774777fbc6e85e004  headers-crc-solid-split.part1.rar
41cae6d834875496cf0cf3a3a0db40203d4413243a6418d335de1e5bb7b901d4  headers-crc-solid-split.part2.rar
85ee6e0dd19c8bc86e652e6b42348cf6b81c0c3d26c7932b136d1cbb12670101  headers-crc-solid-split.part3.rar
2f923f335ba10bd1364757bad007c16f30ea910479f9bf0c557a723f97f860c6  headers-crc-solid-split.part4.rar
0e756a215a41b543e086e78a0f5f4f065704b8034c959588694f8206c32fd4bf  headers-crc-solid-split.part5.rar
457b30ba915f6bf2afc0e28ee82929aa08beedaeb7f1e219c9e6a1f76a130c57  headers-crc-solid-split.part6.rar
6988263fcd352ed23b85f404a4eecaaaeb87bdb75f235fefc1d9ca9ec7b555e2  headers-blake-solid-split.part1.rar
98fd18eee871ba5faaf21857fd753fd17b90da368f0933457cc31da6b63995a1  headers-blake-solid-split.part2.rar
6f69d8a36ec4779802495d78ca331a18edca0072e9b5e004869c896581e72c95  headers-blake-solid-split.part3.rar
9418b8ef5cfc7915cfb61c0e4c6fbbc3153e868b79929a05ece337ebcc3cfc97  headers-blake-solid-split.part4.rar
9ab1d44f5d496949c1d5658d3f26ffdc6e2a8d0846192202c128932b880fa7ea  headers-blake-solid-split.part5.rar
098a1399bc31b003227efc730fca2e5d5e3b47dfbf9f79575ba96f364beb671c  headers-blake-solid-split.part6.rar
```
