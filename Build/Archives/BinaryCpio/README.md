# Binary cpio qualification and replay

[WIRE.md](WIRE.md) describes the binary record layout, entry semantics and reader limits. The brief and fixtures use published manuals and standalone CLI observations. The producer archives came from two actual GNU cpio binaries on machines with different word byte order.

## Producer archives

GNU cpio 2.15 was run with `-o -H bin --reproducible --owner 0:0`, with native x86-64 on Ubuntu WSL for little-endian and Debian s390x under QEMU user-mode 8.2.2 for big-endian. `producer_input.py` fixes path order, file content, modes and timestamps. `regenerate-producer.sh` invokes the two producers. The wide member contains the byte sequence `00` through `ff` repeated 256 times, followed by ASCII `END`. Its length is 65,539 and SHA-256 is `72c4633e2adc884c3965eddd157448bc0fdab0514e4acd06953c922bbdd596b3`.

| Fixture | Bytes | SHA-256 |
| --- | ---: | --- |
| `fixtures/gnu-bin-le.cpio` | 512 | `66023d69bc5053597c65c398bf106203e8c0eb15f8100e5f02ebcc6a2e0f922e` |
| `fixtures/gnu-bin-be.cpio` | 512 | `1b28e946f64cc00a6f9606cdfc9029c001673c30a00ba1c3ebfd7c79f296d7b8` |
| `fixtures/gnu-bin-le-wide.cpio` | 66,048 | `56caacddb0377e4859c495c79cdb18cefb577ee59b057541c7fe83b8bcea338c` |
| `fixtures/gnu-bin-be-wide.cpio` | 66,048 | `e700dd01ced2ec5210ceb8d598bfd3fa4bbbcd9bfa2ed9ca83be5351c0195e6c` |

The 512-byte archives contain `d`, `d/ab` (hex `41 00 42`), `empty`, `even` (hex `45 46`), `sym` → `d/ab`, `oddlink` → `empty`, and `hard` (same inode and bytes as `d/ab`). The ordinary header offsets are `0, 28, 64, 96, 130, 164, 204`. The trailer occupies bytes `240` through `277`; the remainder is zero transport padding. The wide archives have their trailer at offset `65572`.

`controls/` contains 31 short constructed inputs. [fixture-manifest.json](fixture-manifest.json) gives the length and SHA-256 for all 35 files and the complete hex for each control. [observed-oracles.json](observed-oracles.json) gives complete stdout, stderr and exit codes for the 70 list commands, along with exact extracted content, link targets, inode grouping, timestamps and exit codes for 24 filesystem extractions. Some reader listings vary with locale or local timezone. The replay verifies exit and diagnostic presence for all listings and additionally checks the known good Windows listing names, exact extracted bytes and filesystem behavior.

## Replay on the observed host

Run in PowerShell with Python 3 and the Ubuntu WSL distro. Copy this directory to a writable Windows scratch directory. The replay uses the Windows `System32\tar.exe` (bsdtar/Libarchive 3.8.9). The Ubuntu distro had `libarchive13t64:amd64` version `3.7.2-2ubuntu0.9` available to the isolated Ubuntu bsdtar executable. All downloads are hash-pinned and unpacked under `oracles/`. The preparation script uses existing `curl`, `dpkg-deb`, `tar` and `sha256sum` without installing the packages. The s390x GNU cpio package and matching loader come from Debian. The Ubuntu archives provide native GNU cpio, the QEMU emulator, and the Linux Libarchive CLI. [GNU cpio s390x package](https://packages.debian.org/trixie/s390x/cpio/download), [s390x libc package](https://packages.debian.org/trixie/s390x/libc6/download), [Ubuntu GNU cpio package](https://packages.ubuntu.com/noble/cpio)

```powershell
$replay = 'D:/Dev/Scratch/OfficeIMO-binary-cpio-replay'
New-Item -ItemType Directory -Path $replay
Copy-Item Build/Archives/BinaryCpio/* -Destination $replay
$wslReplay = wsl.exe --distribution Ubuntu -- wslpath -a -u $replay
wsl.exe --distribution Ubuntu -- bash "$wslReplay/prepare-oracles.sh"
wsl.exe --distribution Ubuntu -- bash "$wslReplay/regenerate-producer.sh"
python "$replay/make_controls.py"
python "$replay/replay.py"
```

The normal replay checks the saved hash manifest and runs both Windows Libarchive and GNU cpio for the list cases. GNU cpio and Linux Libarchive each extract the same 12 selected archives into isolated temporary folders. It checks the complete producer records field by field against the known inputs, exercises regular payload extraction through Windows Libarchive, and verifies the unsigned modification times using exact filesystem seconds. Use `--record` only to deliberately replace the saved baseline with newly observed results.

The two supplemental controls vary only the declared length of a NUL-terminated
ordinary name or trailer. Both tools accept the extra terminal NUL on the
ordinary name. GNU cpio accepts the extra NUL on the trailer. Libarchive treats
that record as an ordinary entry and then reports the missing canonical trailer.
OfficeIMO accepts the ordinary name and requires the canonical trailer length.
