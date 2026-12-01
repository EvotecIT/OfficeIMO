# Independent 7z AES fixtures

The reference archives were produced with 7-Zip (z) 26.06 x64 under Linux.
The `hand-*` archives were serialized independently from the 7z container
grammar and checked using the same 7-Zip binary. They contain original,
inert test inputs. The fixtures are frozen by the [SHA-256 inventory](fixtures.sha256).

Use the public fixture password `Orbit!Fixture` unless noted below. The byte
files hold the expected payloads for all readable specimens.

| Fixture | Public test password |
| --- | --- |
| `unicode-header`, `hand-salt-and-iv` | `Za\u017c\u00f3\u0142\u0107-e\u0301-\U0001f52d` (C# escapes) |
| `hand-direct-key` | `0123456789-Long-key-inert` |
| `hand-direct-key-zero-extension` | `a` |
| `hand-empty-password` | Empty string |
| `hand-different-password` | `Orbit!Fixture` for the header, `Independent-data-key` for the data |

`data-copy` and `header-copy` contain `empty.bin` and `plain.bin`.
`data-lzma`, `data-bzip2` and `header-compressed` contain `plain.bin` and
`repeat.bin`. The latter uses a solid AES→LZMA2 data folder and an
separately encrypted AES→LZMA header. `data-aligned` contains `aligned.bin`.
`header-copy`, `empty-header`, and `unicode-header` exercise encrypted
metadata. The clear metadata in the data-only archives remains listable
without a password.

The malformed fixtures separate outer-header and stored-pack CRC failures
from a decoded CRC failure. The no-decoded-CRC fixture has no password
verification evidence. The extra-block fixture is rejected by this
reader's exact ciphertext extent policy. Nonzero filler inside an exact
extent is ignored.

`nonsolid-same-key.7z` is separate from the 40-file frozen replay. Its SHA-256
is `40f13fab178ecb0d27958b9c7ef5725e9de39f0465acd363e1138a6368fdccd5`.
7-Zip (z) 26.06 produced it with
`-t7z -m0=Copy -ms=off -mhe=off -mhc=off -mtm=off -mta=off -mtc=off -mmt=1 -pOrbit!Fixture`.
It reported 12 independent folders and independently extracted each correct
member. The 33 bytes of `file-NN.bin` are SHA-256 of NN as a little-endian
uint32 followed by NN as one byte, for indices 0 through 11.
