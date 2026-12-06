# Solid RAR29 clean-room evidence

The [wire specification](V29-SOLID-WIRE.md) qualifies one clear legacy RAR volume containing independently reset solid groups. The compressed profile uses unpack version 29, method `0x33`, and a 64 KiB window. It includes the verified forms of interleaved or leading Store. The repository copy adjusts three relative links, and replay checks the original reviewed brief after reversing those changes.

The [retained fixtures](../../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/solid-v29/) cover the following cases. All payloads are deterministic synthetic bytes.

| Retained case | Origin and behavior |
| --- | --- |
| `native-s2-groups`, `native-s-full` | RARLAB 6.24 produced disjoint two-member groups and one uninterrupted group. Both use exact declared packed extents and group histories. |
| `native-s2-file-times` | RARLAB 6.24 produced the same two-member groups with verified fractional modification-time headers. |
| `native-store-interleaved`, `native-store-leading` | RARLAB 6.24 produced Store inside an active LZ group and Store before a clear LZ group start. Interleaved Store bytes are absent from the compressed history. |
| `authored-terminal-00-direct` | The continuation begins with a main command at bit zero using the preceding member's final Huffman tables. |
| `authored-terminal-01-new-base`, `authored-terminal-01-new-delta` | The continuation starts with new widths against a zero or retained baseline. Both preserve required match state. |
| `authored-window-65536-across-boundary` | A continuation addresses the exact 64 KiB distance after more than 64 KiB of predecessor output. |
| `authored-new-table-low-resets` | The new table clears a carried low-distance run and its remembered nibble. |
| `authored-direct-low-remaining-9`, `authored-store-low-remaining-9` | After six uses in the predecessor, the continuation encodes exactly nine remaining uses. A Store record leaves the count unchanged. |
| `independent-direct-chain-next-reset-00` | A separately authored third member uses matches from its two predecessors. The next clear member starts fresh despite the preceding `00` selector. |
| `control-first-data-crc`, `control-dependent-data-crc`, `control-valid-first-with-altered-history` | The required predecessor checksum and selected member checksum cover distinct data. The separate reset remains readable after an earlier bad checksum. |
| `control-opaque-store-data-crc` | The intervening Store checksum fails. The later LZ plaintext is independent of Store bytes. The two primary readers report different selected statuses. |
| `control-dependent-extra-packed-byte`, `control-dependent-trimmed-packed-byte` | Extra packed data and an incomplete terminal fail the managed extent contract. The native readers show differing tolerance. |
| `control-next-group-stale-match-after-00`, `control-orphan-solid`, `control-clear-store-before-dependent` | A group reset has no last match. A dependent first physical file has no group to inherit. The clear-Store/continuation layout remains outside the qualified profile given differing oracle outcomes. |

RARLAB 7.23 and 7-Zip 26.06 returned exact bytes for the supported solid cases. The pinned libarchive 3.7.2 observation records its stopping point at the first compressed continuation. The reports preserve test outcomes, selected extraction results, and output identities independently of the managed reader.

## Portable replay

Use Python 3.12 and Linux x86-64, including WSL. Supply the executable and library paths for the four exact binaries in the [tool manifest](../GeneralLz/evidence.json). The script requires a fresh Linux output directory with POSIX file modes and nanosecond mtime. It fixes input permissions and timestamps, removes inherited RAR options, and performs native listing, testing and selected extraction.

```sh
umask 077
python3 -B Build/Archives/RarLegacy/Solid/replay.py /tmp/officeimo-rar29-solid-proof \
  --rar624 /path/to/rar624/rar --rar723 /path/to/rar723/rar \
  --seven-zip /path/to/7zz --libarchive /path/to/libarchive.so.13.7.2
```

Replay checks all 37 [primary observations](observations.json), eight [low-distance alternatives](low-boundary-observations.json), and four [independently authored controls](independent-observations.json). It compares the 22 retained archives byte-for-byte with the regenerated files. The full command-by-command traces were independently replayed before the curated fixture set was produced.

| Frozen source | SHA-256 |
| --- | --- |
| Wire brief | `462419e1677a8b4844c4a7616b757443f07c068705e25d009f75e4d84062f1d8` |
| Full solid research manifest | `b26e6775b3d283d1341d0e47b90f59d2fadda118bb64ae2784c400f202f6e7ad` |
| Primary observations | `f84b203dcb101e9d5a4e5b0aeada62503984c6c43a9548f614197099ed90aa1f` |
| Native known-plaintext traces | `8ebbbebdbd1bdc85d541a8b323f8d9ec41ba361bfa94dfac679e5bcb61808d69` |
| Low-distance supplemental manifest | `bb100232f04b4a474c9d0ca8d39824ee2f4ea10a65652491093b2f9e86586` |
| Low-distance observations | `bcddb5e7366683a85639d7fbeb63661fe218caa06153d5bb6d1d0b04bef5104f` |
| Separate independent observations | `8b586c3ae2205d946df626a66bf725b82e0aa37abc7612cee2c8b49cead27ba1` |
