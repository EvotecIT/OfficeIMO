# Legacy RAR29 solid-split evidence

The [wire supplement](V29-SOLID-SPLIT-SUPPLEMENT.md) covers the intersection of the standalone solid and ordered split profiles. It qualifies unencrypted old- and new-name RAR4 volumes with regular version-29 method-`0x33` members and a 64 KiB dictionary. Every nonfinal volume has an open file part. Each volume has a checked footer followed by exact EOF.

The [fixture index](../../../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/split-compressed-v29/combined/cases.json) gives ordered paths, expected member lengths and SHA-256 values, and replacement-volume numbers for each control.

| Fixture | Verified behavior |
| --- | --- |
| `native-new`, `native-old` | RARLAB 6.24 produced one uninterrupted solid group in both naming styles. Their logical packed bodies equal the same native unsplit solid archive. |
| `native-reset` | RARLAB 6.24 produced two independent groups. Both starters span volumes. Their direct continuations use the starter's tables and match history. |
| `direct-and-reset` | Physical seams cross the predecessor's terminal Huffman code and the dependent's first inherited match code. The following file resets. |
| `delta-and-reset` | A physical seam crosses the dependent's retained table declaration. The first match still uses predecessor history. |
| `last-byte-history` | The dependent copies the last decoded byte of its split predecessor. The next clear file resets. |
| `controls/changed-history-rechecked`, `controls/predecessor-crc-contradiction` | Two replacement parts change the predecessor's history with every check repaired, causing the dependent CRC to fail. The other control changes only the claimed predecessor CRC and its covering headers. Independent reset output stays exact. |
| `controls/wrong-table-selector-direct`, `controls/wrong-table-selector-delta`, `controls/misstated-repeated-solid-bit` | Opposite table-entry modes break dependent decoding. A changed repeated solid bit makes the successor metadata inconsistent. |

## Independent checks

Independent reassembly checked all 56 frozen artifacts, 23 positive physical volumes, 19 logical members, and five controls. Pinned RAR 7.23 and 7-Zip 26.06 returned 76 exact selected outputs across original and independently rejoined archives. The rejoined native continuous bodies matched the native unsplit bodies.

A disjoint RARLAB 6.24 `-s2` witness used different plaintexts in its two groups. It qualified both naming styles and placed a seam after the first packed byte of a dependent file. A separate history control flipped one bit at packed offset 2,048 in the first member. Its decoded output changed only at byte 2,000. After repairing that predecessor's and the physical CRCs, both readers accepted the predecessor, emitted the same one-byte difference in its dependent, and rejected the dependent's original CRC. The independent next group and its continuation remained exact. A restrictive-umask rerun reproduced the independent report byte-for-byte.

| Frozen evidence | SHA-256 |
| --- | --- |
| Reviewed wire supplement before repository link and replay adaptations | `a55d38826ad9ec56648649b85eb03d0e53f4f6f73b49eef893bb6a135e7ca73a` |
| Observations | `2620845c407c9c387f609caf1e0e2eba0e501550215f0a381e3fa255d5321296` |
| Research manifest | `84df1cdb2d6af746832e9ab18e1bfee5161b5ce7cbbd195de3fef8b48a1a0303` |
| Independent qualification note | `a2e9b660b715fd2015bbd72f37d89be4180ea31d4a005a9f312bfc11627d1f53` |
| Independent frozen replay report | `d5b434ea40d47406db4d4980389e4ddd616dcc1dda910e8fec54e794236fb94d` |
| Disjoint native witness report | `4f36764a1b79ef30328db78f9c5eb7377e2f68f95b2466c8679ef153ab371324` |
| Disjoint one-byte history change report | `96a4cca4aa507160eddd79c83d522435e2fe1d6faecf6c87ad9068ab84f08f86` |

## Portable replay

Use Python 3.12 and Linux x86-64, including WSL. Supply the executable paths for the exact tool versions identified in the [observations](observations.json). The replay requires a fresh Linux output directory. It uses repository-local evidence, including the retained standalone group-reset fixture. It reproduces all 56 artifact hashes from the [research manifest](research-manifest.json) and checks the 30 retained physical files.

```sh
umask 077
python3 -B Build/Archives/RarLegacy/CompressedSplit/Combined/replay.py \
  --out /tmp/officeimo-rar29-solid-split-proof \
  --rar624 /path/to/rar624/rar --rar723 /path/to/rar723/rar \
  --seven-zip /path/to/7zz
```
