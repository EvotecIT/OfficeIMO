# Reproduce the CAB set evidence

All cabinet and member bytes come from original synthetic inputs. Microsoft
MakeCab creates the cabinets. Windows FDI and Linux cabextract verify extraction
independently of the OfficeIMO implementation. No third-party encoder or decoder
source was consulted. The FDI harness uses the documented callbacks and only
opens the caller-supplied cabinet byte arrays. It captures the expected outputs
in memory and does not execute archive members.

## Pinned tools

| Tool or source | Version or package | SHA-256 |
| --- | --- | --- |
| [MS-CAB] PDF | v20110304 | `09f796a493547697ed7d4bc36222ac132bf3ca1bd6b1da76fbdc3b38b5307709` |
| Windows MakeCab.exe x64 | 5.00 (WinBuild.160101.0800) | `070a98b4f7c03f99048a10f490d5916a9a98417e0d0de2c414c76b3dd00cb35e` |
| Windows Cabinet.dll x64 | 5.00 (WinBuild.160101.0800) | `61b200e5cfd4de76bee0e96ff52ec1bfa1ec821bd965baf23569f21a5b5117c8` |
| Ubuntu Noble cabextract package | cabextract_1.11-2_amd64.deb | `69dc460096e894154eb3746baa65e8bcb1e09dc360d5f33288525abdad9ca5c2` |
| Ubuntu Noble libmspack package | libmspack0t64_0.11-1.1ubuntu0.24.04.1_amd64.deb | `7006693754e8430369195fade53c566eb0a97abe5638f105f8b707c368e56d22` |
| Extracted cabextract executable | 1.11 | `e27a264a4e6b3687aeacdaacb5874e9b59dc1aa2bc7e6c2145d48ea3edf8be6e` |
| Extracted libmspack.so.0.1.0 | from pinned package above | `58d0488d261f679de65b85f6ecf28b8ee80a161a01993104c58d9eb0f79553f6` |

Python 3.10+ and its standard library run the replay. A native MakeCab build may
differ across Windows updates. The pinned Windows executable and DLL are
required for the exact reproduced hashes and recorded FDI results. Python's
zlib independently verifies each reconstructed MSZIP data frame and rejects
the first frame ending in the second cabinet unless given the preceding history.

## Generate and verify

Run the following using 64-bit Windows Python from this directory. The working
directory supplied to `generate` and the report paths must be new.

```powershell
python replay.py generate replay-fixtures
python replay.py structure replay-fixtures replay-structure.json
python replay.py fdi replay-fixtures replay-fdi.json
```

The `structure` and Linux replays also work directly on the retained synthetic
cabinets in `evidence/fixtures`. Payloads are regenerated from the recipe.
After extracting the pinned Linux packages in a fresh local directory, run
this example on Ubuntu 24.04 amd64. These are replay-only tools.

```sh
mkdir pinned-oracle
cd pinned-oracle
apt-get download cabextract=1.11-2 libmspack0t64=0.11-1.1ubuntu0.24.04.1
printf '%s  %s\n' \
  69dc460096e894154eb3746baa65e8bcb1e09dc360d5f33288525abdad9ca5c2 cabextract_1.11-2_amd64.deb \
  7006693754e8430369195fade53c566eb0a97abe5638f105f8b707c368e56d22 libmspack0t64_0.11-1.1ubuntu0.24.04.1_amd64.deb |
  sha256sum --strict --check || exit 1
for package in ./*.deb; do dpkg-deb -x "$package" unpacked; done
cd ..
export LD_LIBRARY_PATH="$PWD/pinned-oracle/unpacked/usr/lib/x86_64-linux-gnu"
python3 replay.py cabextract replay-fixtures replay-cabextract.json \
  pinned-oracle/unpacked/usr/bin/cabextract replay-extracted
cmp replay-structure.json evidence/structure.json
cmp replay-fdi.json evidence/fdi.json
cmp replay-cabextract.json evidence/cabextract.json
(cd replay-fixtures && sha256sum --strict --check ../evidence/SHA256SUMS)
```

The replay checks the loaded libmspack file reported by `ldd` under the same
environment used for cabextract. The structure report lists each part's SHA-256,
expected member hashes, physical records, and the recomputed checksum of every
physical piece. The FDI report records callback events, exact output hashes and
continuation controls. The Linux report records exact output equality or the
qualified profile-specific oracle difference. Cabinet inputs are the `*.cab`
files. The `*.bin` files are deterministic reference plaintext and can be
regenerated. The DDF, INF, RPT and MakeCab log are tool artifacts.

## Case map

| Case | Shape and independent result |
| --- | --- |
| `store` | Three parts, two split Store frames, origin PREV backlink, same raw plaintext with both oracles |
| `mszip` | Two parts, one split MSZIP frame, zlib confirms dictionary dependence across the seam, both full oracles exact |
| `lzx` | Three parts, LZX window 32 KiB, two split frames, both full oracles exact |
| `tiny` | One Store frame divided into three physical pieces, cabextract exact, FDI error 7 |
| `dense` | Three member descriptors repeated at the same seam, both full oracles exact |
| `linked` | Three cabinets linked without logical folder continuation, both full oracles exact |
| `bothfolders` | Middle cabinet ends one folder and begins a different outgoing folder, both full oracles exact |
| `aligned` | Complete-frame seam with no zero expanded-size record, FDI exact, cabextract exit 1 |
| `zero_residual` | Exact complete Store payload in nonterminal record, zero packed-length terminal record, both full oracles exact |
| `reserve` | Matching nonzero reserve widths, both full oracles exact. FDI controls also verify inclusion of the nonzero reserve bytes in a fragment checksum. |

Windows Expand.exe build `5.00 (WinBuild.160101.0800)` gives error `0x80070032`
on the three primary cross-volume cases. FDI via Cabinet.dll, using the
explicitly provided dictionaries of caller volumes and expected members, is
the Windows oracle for these outputs. The independent Ubuntu decoder accepts
the primary Store, MSZIP and LZX cases.

[MS-CAB]: https://download.microsoft.com/download/4/D/A/4DA14F27-B4EF-4170-A6E6-5B1EF85B1BAA/%5BMS-CAB%5D.pdf
[FDI extraction and callbacks]: https://learn.microsoft.com/en-us/windows/win32/api/fdi/nf-fdi-fdicopy
[FDI notification behavior]: https://learn.microsoft.com/en-us/windows/win32/api/fdi/nf-fdi-fnfdinotify
