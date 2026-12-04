# RAR5 AES-256 standalone solid profile

This profile covers standalone, non-volume RAR5 with known-size regular members. It extends the [standalone AES wire contract](RAR5-AES-WIRE.md) with the [existing version-0 solid codec rules](../../../Docs/officeimo.rar5-solid-split-specification.md). The independently verified wire brief has SHA-256 `19943eb95152450fc0dc3aa483d9fea1efb93386f8d0c5910f9a9e6cb97f3716`. [RARLAB format note](https://www.rarlab.com/technote.htm)

The main header's solid bit is set and its volume flags are clear. Each member has RAR5 compression version 0, method 3, a version-0 member encryption record and exactly one supported unpacked integrity field. Public headers use member encryption flags 3 and the keyed integrity transform. Encrypted headers use an archive encryption record with flags 1, an independent IV for each header, and member encryption flags 1 with ordinary unpacked integrity. Each member also has its own CBC data IV. Verify the password record and require the member ciphertext length to match the final compressed extent rounded up to 16 bytes.

The compression solid bit preserves the previous compressed group's history even though the next file starts a separate CBC chain. For a selected continuation, decrypt, decode and verify every required predecessor in archive order. Charge the corresponding expanded bytes, decoding, key derivation and ciphertext work. An independent starter opens a fresh codec state. Publish a selected continuation only after its predecessors and its own unpacked size and integrity checks succeed.

The qualified archives contain only regular file records between their main and end headers. Mixed encrypted and clear members, services, stored interleaves, opaque records, trailing bytes, prefixed input and split volumes are beyond this standalone profile.

## Native fixtures

The fixtures in [IndependentRar5Encryption](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption) were produced by RARLAB RAR 7.23 on Linux. The source was synthetic. Each positive contains `a.bin` (starter), `b.bin` (continuation), and `c.bin` (new starter). The native producer used `-m3 -md128k -s=2f -qo-`, with `-htc` or `-htb` and `-p` or `-hp` as indicated below. It uses exponent 15. Both UnRAR and 7-Zip returned all twelve selected member outputs byte-exact. An independent observer also checked the declared framing and repetitions, decrypted every encrypted member, compared its packed bytes with the clear native archive, and rebuilt a clear archive from those bytes. UnRAR returned the original payloads from the reconstructed archive.

| Fixture | Header mode | Member integrity | SHA-256 |
| --- | --- | --- | --- |
| `data-crc-solid.rar` | Public | Keyed CRC-32 | `1847941159a546223d9eb18432738507df041c8a1ceb10754bf3ec6b7817a1ea` |
| `data-blake-solid.rar` | Public | Keyed BLAKE2sp | `a1d46701773f261518a11347d0d3a8b2d3f3ad91131425d87538fc48c416d825` |
| `headers-crc-solid.rar` | Encrypted | CRC-32 | `ec527bb0a956bb648760213d7c895ecba232645b5b31fd3f7e570eb1b24b6436` |
| `headers-blake-solid.rar` | Encrypted | BLAKE2sp | `1493a6eba0502b64f8aba91db32d92258e257e3d0405b4afc9f0b505bdf5ee0e` |
| `headers-crc-solid-services.rar` | Encrypted | CRC-32, with service records | `71b2db767d7adb391efab3a09b17d15629cae6fb45b8cf4b64d586375de35efd` |

The CRC-32 fixtures use the synthetic password `Archive-fixture-2026`. The BLAKE2sp positives use `Zażółć-鍵-🙂`.

| Payload | Bytes | SHA-256 |
| --- | ---: | --- |
| `a.bin` | 56,997 | `0efc90fb646394d16e772a86af51b9d2022f9cddb2acce3fa7c2129ecfadd3a4` |
| `b.bin` | 60,866 | `a12295734b95fe3cfccf42f689567f418415a861234523c48523c63e8545ea24` |
| `c.bin` | 787 | `aaed5ab651f06f69969359790e212b67dd624caf07848c6b24566f70b96da110` |

The focused managed tests build two negative controls from the public CRC-32 fixture. Changing its four-byte keyed CRC field at byte 34 and recomputing the enclosing primary header CRC isolates failure to the unselected predecessor's payload integrity check. Removing bytes 16 through 26,687 takes out its complete first member. The remaining encrypted continuation has its original header, IV and ciphertext, with no preceding codec group. Selecting `c.bin` from the first control succeeds with the original payload hash because it begins a new group. A separate native control decoded with an empty state does not reproduce `b.bin`.
