# 7z AES fixture provenance and replay

The files use original inert byte strings and public test passwords. They contain no user data or credentials. All fixture generation, parsing, extraction to standard output and command logging stayed in this scratch directory. The clean-room parser implements only the tested records from the published 7z container grammar and uses installed crypto and compression libraries through their public APIs.

## Replay

Copy `verify-fixtures.py`, `format_probe.py` and `fixtures.sha256` to a fresh
scratch directory. Copy the files named in `fixtures.sha256` into its `fixtures/`
directory from the [independent corpus](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentSevenZipAes/).
The replay and generator require Python, the Python `cryptography` package, and 7-Zip.
Install it with `python3 -m pip install cryptography` in the same Python environment
used for replay or generation.

```sh
python3 -B ./verify-fixtures.py --seven-zip /absolute/path/to/7zz
```

To run Python on Windows and 7-Zip in WSL, also pass `--wsl-directory` with
the scratch `fixtures/` directory's WSL path. The frozen observations used
7-Zip (z) 26.06 x64 under C.UTF-8, Python 3.13.17 and cryptography 50.0.2.
The replay checks specimen SHA-256 values, exact decoded bytes and standard
SHA-256 and AES known answers. Every reference command has a 30-second timeout.

The reference executable SHA-256 is f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5. The recorded generation made 85 oracle calls. The frozen replay made 76 calls and verified all 40 file hashes.

Use python -B ./verify-fixtures.py --generate to recreate the corpus. 7zz generates fresh IVs when it writes encrypted archives, so fresh producer files have new SHA-256 values. The independently serialized files reproduce byte for byte. The scratch-only --retain-reference option with --generate preserves existing reference archives and regenerates the synthetic cases.

- [fixtures.sha256](fixtures.sha256) identifies all 40 retained files, including 36 archives and four original inputs.
- The [frozen replay log](replay-oracle.json) captures reference arguments, exits, output lengths and hashes, and stderr. A generation run creates its own `generate-oracle.json` log.
- [wire-observations.json](wire-observations.json) records the stored NextHeader bytes, properties, packed and unpacked extents, bind pairs, CRCs, padding and derived test-key hashes from independent processing.

## Public fixture credentials

The normal test password is `Orbit!Fixture`. The `unicode-header` and
`hand-salt-and-iv` fixtures use `Za\u017c\u00f3\u0142\u0107-e\u0301-\U0001f52d`
with the escapes interpreted as Unicode code points. The direct-key controls
use `0123456789-Long-key-inert` and `a`. The `hand-empty-password` fixture uses
the empty string. The unrelated data password in `hand-different-password`
is `Independent-data-key`, and `KnownWrong` is the negative control.

## Observations

| Fixture family | Behavior |
| --- | --- |
| data-copy, data-aligned, data-lzma, data-bzip2 | Producer AES→Copy, AES→LZMA and AES→BZip2 graphs extract exact bytes. The 39-byte data extent occupies 48 ciphertext bytes. The 32-byte aligned extent occupies 32. The clear header lists with no password. Wrong passwords fail data verification through 7zz. |
| header-copy, header-compressed | The producer stores an encoded NextHeader with AES only, or AES→LZMA. AES→LZMA declares 133 logical AES output bytes for 144 stored bytes and 162 decoded header bytes. The compressed data folder separately uses AES→LZMA2, supplies 71 bytes after AES from 80 ciphertext bytes and decodes 2,639 bytes of two nonempty substreams. Header and ciphertext CRC rules are visible in the wire log. |
| empty-data, empty-header, hand-zero-cipher-extent | 7zz's empty data entry has no payload folder. The header-encryption switch still creates an encrypted metadata folder. A separately built zero-length AES data extent is accepted with no ciphertext block. It provides no positive credential check. |
| unicode-header, hand-salt-and-iv, hand-empty-password | Exact code units work bidirectionally with a decomposed character and an astral character. Using NFC or removing the astral character fails. An empty password is represented as zero password bytes, and 7zz accepts it when its password prompt receives a blank line. |
| hand-zero-power, hand-salt-only, hand-iv-only, hand-unequal-geometry, hand-*-nibble-without-flag | Power zero, zero IV, one-byte and other short IVs, salt-only, IV-only, and independent high-nibble and low-nibble contributions are accepted. Hex 43 41 provides four salt bytes and two stored IV bytes even with the salt add-one bit clear. Hex 83 14 provides two salt bytes and four stored IV bytes even with the IV add-one bit clear. |
| hand-direct-key, hand-direct-key-zero-extension | Power 63 supports both truncating the salt/password byte concatenation to 32 bytes and zero extending a short concatenation. |
| hand-absent-props, hand-empty-props, hand-oversized-props, hand-short-props, hand-truncated-iv | Absent and explicitly empty properties use the same default as explicit Power 0 with no salt/IV. Truncated and extra property bytes fail in 7zz. |
| hand-nonzero-padding, hand-excess-packed, hand-partial-cipher-block | 7zz accepts nonzero filler inside an otherwise exact padded extent and also accepts an extra ciphertext block. A partial cipher block fails. The proposed product profile validates exact padded extent and ignores filler values. |
| hand-same-password, hand-different-password | In the same-password archive, 7zz reaches and decodes both independently salted streams. In the split-password archive, the header password lists names but fails the data's substream CRC. The data password alone fails header decode. The independent probe supplies both and recovers exact bytes. A single-password product API cannot read both portions of this split fixture. |
| hand-packed-crc-bad, hand-plaintext-crc-bad, hand-no-plaintext-crc, hand-folder-crc-only | 7zz gives the same encrypted CRC failure wording for a known bad ciphertext CRC and a decoded CRC mismatch. The independent probe separates them by checking storage first. Wrong credentials return 39 wrong bytes with exit 0 when no decoded CRC exists. With the synthetic folder-only CRC and omitted SubStreamsInfo, the same tool outcome is observed. The independent probe rejects it by checking the folder CRC. |
| hand-truncated-archive, hand-next-crc-bad | 7zz rejects both with no decoded output. The independent parser checks declared NextHeader containment and checksum before any credential work. |

## Unqualified boundaries

- Correct decoded bytes and CRC are separate from an authenticated password or ciphertext. The wire scheme provides no authentication tag.
- The proof covers tested Power values 0, 1, 3, 4, 19 and special value 63. Maximum ordinary powers accepted by other producers, and a particular product KDF time default, remain unmeasured. The wire brief proposes explicit round and hashed-byte caps.
- Password strings containing embedded NUL or malformed UTF-16 are unqualified. The fixture covers the tested Unicode scalar values under WSL C.UTF-8.
- Multiple encoded-header streams, recursive headers, general coder graphs, AES→Delta/filter chains, and a header-encrypted archive with nonempty cleartext data are outside this packet. The empty-file header-only case and distinct data/header keys are verified.
- The bounded fixture parser is evidence for this corpus. Production short-read, cancellation, buffer clearing, path validation and staging behavior still need tests through the product entry points.

See [the wire handoff](7Z-AES-WIRE.md) for the proposed OfficeIMO profile and failure classification.
