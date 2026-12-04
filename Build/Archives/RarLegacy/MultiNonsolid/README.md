# Multi-member non-solid RAR29 evidence

This profile covers unencrypted, single-volume legacy RAR archives with independent method-`0x33`, unpack-version-29, 64 KiB LZ members alongside stored files and directories. The wire brief describes the accepted outer records, fresh LZ state for each member, and how selection distinguishes a damaged payload from a damaged record chain. [Wire brief](V29-MULTI-NONSOLID-WIRE.md)

The primary observation file records 32 native and authored cases, all declared record and payload boundaries, exact plaintext identities, and the three readers' outcomes. The independent file records seven additional archives authored from the frozen brief and checked against the same three readers. [Primary observations](observations.json) · [Independent observations](independent-observations.json)

| Retained cases | Behavior exercised |
| --- | --- |
| `native-mixed`, `native-empty-store`, `native-nested` | LZ members around Store, zero-length Store, and an explicit directory following its child. |
| `native-default-time-64k`, `native-explicit-time-64k` | Odd-second and fractional modification times. The fractional specimen records `2020-01-01 00:00:01.1234567`. |
| `native-defaults`, `native-solid-control`, `control-neighbor-solid-flag`, `control-neighbor-split-flag` | A 128 KiB dictionary and solid or split dependencies outside the profile. |
| `authored-ppm-neighbor`, `control-corrupt-ppm-neighbor`, `authored-method35-neighbor` | Unsupported middle payloads with independently readable neighbors. |
| `control-supported-neighbor-data-crc` | A supported middle payload whose data CRC fails while both neighbors verify. |
| `control-neighbor-header-crc`, `control-neighbor-packed-extent`, `control-neighbor-exttime-short` | An invalid typed header CRC, packed range, or required timestamp field invalidates the outer walk. |
| `authored-terminal-00-store-between`, `authored-terminal-01-following-retained`, `control-carryover-*` | Per-member reset, including a retained table or references that require the previous member's window, match, or recent distance. |
| `independent-stored-neighbor-*`, `independent-opaque-neighbor-*`, `independent-bad-middle-header`, `independent-stale-*` | Separately authored controls for both terminal selectors, Store and opaque neighbors, an invalid outer header, and stale match state. |

The packed SHA-256 values are `311a1df402dfdabd7cb87e406cf303eed2283dbfa370a32e826c58d94c3487a1` for `A-FIRST.BIN`, `c6655898edef0a67e26f0ec8f4874cbe57104637318da11f14cdf1a6f1679341` for `C-SECOND.BIN`, and `f44743da7cf9cd24280bf06ef8b50f683aadbbf9e1921fbc23aac5847cb87748` for `D-DOCS/PAGE.BIN`. These streams match the corresponding standalone 256-byte-distance, 8192-byte-distance, and recent-distance witnesses. [General LZ evidence](../GeneralLz/README.md)

## Replay

Use Python 3.12 on Linux x86-64 or WSL with the exact native builds listed in the tool manifest. Pass a new output directory on a Linux filesystem that supports POSIX file modes and nanosecond modification times. The replay sets the producer input modes and timestamps, checks the tool hashes, and compares decoded bytes, native observations, and retained archives. [Tool manifest](../GeneralLz/evidence.json)

```sh
python3 -B Build/Archives/RarLegacy/MultiNonsolid/replay.py /tmp/officeimo-rar29-members-proof \
  --rar624 /path/to/rar624/rar --rar723 /path/to/rar723/rar \
  --seven-zip /path/to/7zz --libarchive /path/to/libarchive.so.13.7.2
```

The repository wire brief updates relative links from the frozen `3664a3e9737bc6e77edaf8eb1371089ec289df649fcf67d44cff1a45ebf650ba` copy. Replay verifies it by reversing those link changes. The full qualification checksum manifest has SHA-256 `eb1f09922398063ac7a459006d1fc9801ca097c0f1182cbb8dc300feff37e7d1`. The independent observation file has SHA-256 `4b57fa9397a6c2e66e72bfa9772475ce7c987bd6919e02474690e20da93505b0`. Replay writes the regenerated corpus, including the primary plaintexts, to the requested output directory. [Retained fixtures](../../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/multi-nonsolid-v29/)
