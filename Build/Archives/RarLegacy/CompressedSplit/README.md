# Legacy RAR29 compressed-volume evidence

The [wire specification](V29-COMPRESSED-SPLIT-WIRE.md) qualifies ordered, unencrypted, non-solid RAR4 volume sets using version 29, method `0x33`, and a 64 KiB dictionary. It describes the physical file-part checksums, packed byte stream, and exact end records. The replay uses the checked-in Python evidence and the pinned native tools. Its known-plaintext observer checks commands against supplied synthetic source bytes.

The [fixture index](../../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/split-compressed-v29/cases.json) gives exact ordered volume filenames, archive hashes, selected member lengths and SHA-256 values, and how to assemble each control. Retained controls store the changed volume only.

| Fixture | Verified behavior |
| --- | --- |
| `native-new` | RARLAB 6.24 produced `set.part01.rar` through `set.part06.rar`. Two split files precede an independent unsplit file. A shared physical volume closes the first and starts the second. |
| `native-old` | RARLAB 6.24 produced `set.rar`, `set.r00`, `set.r01`, and `set.r02`. The two split members and final unsplit member have the same decoded and packed identities as the new-name archive. |
| `authored-initial-and-match-seams` | Physical cuts cross the initial table and the Huffman code for a match command. |
| `authored-retained-table-seam` | Physical cuts cross a retained table declaration. The middle part has two packed bytes. |
| `controls/damaged-part-rechecked` | The replacement part keeps valid physical and interim checks. Both readers reject the damaged first member, and the later two members remain exact. |
| `controls/wrong-interim-crc` | The declared interim checksum differs from the intact bytes. RAR accepts the resulting output and 7-Zip reports failure. The strict profile checks the represented checksum. |
| `controls/different-repeat-name` | The successor contradicts the first member's name while the checksums remain valid. |
| `controls/later-table-seam-bit-rechecked` | A changed bit corrupts the retained table with all physical checks repaired. |

The full [observations](observations.json) and [research manifest](research-manifest.json) include regenerated variants for missing and reordered volumes, repeated unpacked size, and a damaged part with its original interim CRC. The independent replay verified all 16 positive physical volumes and returned 32 exact selected outputs across original and independently joined archives. A separately generated old- and new-name corpus corroborated the split and footer CRC domains. Both readers also accept a [native old-name boundary case](Boundary/README.md) with no open member on one nonfinal volume and 41 trailing zero bytes. That producer shape is outside the frozen exact-EOF profile.

The independently qualified interaction with solid groups has a [separate wire supplement and replay](Combined/README.md).

## Portable replay

Use Python 3.12 and Linux x86-64, including WSL. Supply the executable paths for the exact tool versions identified in the observations. Pass a new Linux output directory. Replay sets the producer input modes and timestamps, removes inherited RAR options, runs both readers, and verifies all 66 regenerated artifact hashes and all 20 retained archives.

```sh
umask 077
python3 -B Build/Archives/RarLegacy/CompressedSplit/replay.py \
  --out /tmp/officeimo-rar29-split-proof \
  --rar624 /path/to/rar624/rar --rar723 /path/to/rar723/rar \
  --seven-zip /path/to/7zz
```

| Frozen evidence | SHA-256 |
| --- | --- |
| Reviewed wire brief before repository link and replay adaptations | `42eaab5820f03dcdc5bd6635e7cdfc54bbaa2f3e98f290c5ebc4a867dc6a87ef` |
| Observations | `96fe9e5cf452a6ceb77c63d7d8f914a0949e6d9a3b4c07e908b5c591896efcda` |
| Research manifest | `9335147cceda8ee5dd964b9e872465ed59323cb1f21758c92464d20b5972dc41` |
| Independent qualification note | `f8b85aa602fef23af95cc446a8d600255ecd6bab56871f1704cf44db02205801` |
