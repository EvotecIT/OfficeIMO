# Replay ZIP XZ evidence

The [wire brief](WIRE.md), [fixture hashes](evidence/SHA256SUMS) and [reader observations](evidence/observations.json) describe and qualify ZIP method 95. The managed tests retain a [subset of the fixtures](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZipXz).

The native ZIP fixtures come from 7-Zip 26.06. The separately authored envelope controls carry full XZ Streams produced by XZ Utils 5.4.5. The replay uses the documented wire records and public command-line interfaces. It has no third-party implementation source or transcribed codec.

## Pinned tools

| Tool | Source | SHA-256 |
| --- | --- | --- |
| 7-Zip 26.06 Linux x64 package | [7-Zip vendor release asset](https://github.com/ip7z/7zip/releases/download/26.06/7z2606-linux-x64.tar.xz) | `2b539cf067b2ad48e1baa5093dbaa8818b73542d1222a0ffde9dc5f2922ea62e` |
| 7-Zip 26.06 `7zz` | Executable from the vendor package | `f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5` |
| Windows bsdtar 3.8.9 | `C:\Windows\System32\tar.exe` | `a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e` |
| Ubuntu Noble `libarchive-tools` 3.7.2-2ubuntu0.9 | Authenticated APT package metadata | `fdf82db06032e81bda08a6723dbfeea4fe3cb05a6efb3ac1469c1aa9264fbd15` |
| Linux bsdtar 3.7.2 | Executable from the package | `28f67b5fe23d5592ae3460dabc2ff4960f83ca527f47896d2736ec23e7a05e96` |
| Linux Libarchive 3.7.2 | Installed matching Noble runtime | `2d8605282b26359a0994017373bff09fc7c9a6ed9ab7e1a4fd980b8ffcf1cd40` |
| XZ Utils 5.4.5 | Ubuntu Noble `/usr/bin/xz` | `9e38d1c49a0817d6c73e49b912a99baf88b8880da472289b43d3e2adfb2b522e` |
| liblzma 5.4.5 | Installed matching Noble runtime | `26b37d25f7ca2a2d348de8ecabacda12e921cd933b21fa069a179760db77219d` |

The libarchive command came from `apt-get download libarchive-tools=3.7.2-2ubuntu0.9` and was unpacked into scratch with `dpkg-deb -x`. The replay verifies the library pins against the Linux executables' resolved dependencies before generating evidence. Windows bsdtar was used with actual seekable files. Linux bsdtar measured the nonseekable stdin route. These measurements do not depend on Windows stdin passing WSL pipe bytes.

The initial Ubuntu Noble producer candidate was `ziptool` and libzip 1.7.3-1.1ubuntu2. The real method-capability call returned zero for XZ in both directions. The CLI accepted the attempted method arguments but produced Stored entries with method 0 even for 8 KiB that compresses strongly. They establish the limits of that build. The native producer used in the replay is independently verified as method 95.

## Reproduce

Run in Ubuntu WSL from the checkout root. Extract 7-Zip into `tools/7zip` and the Debian libarchive-tools package into `tools/libarchive` under the same scratch directory. The output path must be new and visible to Windows bsdtar. The Windows tar hash is from Windows 11 26H2 build 26300.9974, with tar component version `10.0.26100.9711`. [Microsoft update KB5132061](https://support.microsoft.com/en-us/servicing/os/windows-11/2026/11/kb5132061-windows-11-24h2-25h2-26h2-security-update)

The replay creates four synthetic plaintext inputs, produces the native archives, authors explicit ZIP envelope controls around native XZ, then independently verifies reads. It compares exact bytes and distinguishes nonzero reader exits from verified delivery.

```bash
scratch=/mnt/d/Archives-zip-xz-replay
out="$scratch/fixtures"

cd Build/Archives/ZipXz &&
python3 -B replay.py --out "$out" --seven "$scratch/tools/7zip/7zz" \
  --bsd /mnt/c/Windows/System32/tar.exe --linux-bsd "$scratch/tools/libarchive/usr/bin/bsdtar" &&
cmp evidence/SHA256SUMS "$out/SHA256SUMS" &&
cmp evidence/observations.json "$out/observations.json" &&
(cd "$out" && sha256sum --strict --check --quiet SHA256SUMS)
```

The stable corpus contains **37 ZIP cases and 41 fixture hashes**. It records both actual plaintext and its SHA-256. A method-14 control and an empty stored native member are included as boundary witnesses.

The mixed PowerPC-filter control verifies both payloads with the native readers. The unsupported-profile test substitutes an unknown filter ID, repairs the block header CRC and verifies the stored sibling.
