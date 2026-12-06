# Replay the Unix compress fixtures

The [wire brief](WIRE.md) describes the measured profile. The replay
contains 79 archive cases, including 16 ncompress-produced streams,
and 148 archive/plaintext hashes. The managed suite retains a [curated subset](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentUnixCompress).
Only native tools and public documentation were used to determine the
wire behavior.

Use Python 3.12.3 and the pinned binaries. Use a Windows-visible scratch
directory with a Windows ACL that bars untrusted accounts from modifying
or replacing the directory, its contents, or the path used to reach it.
A private directory under your Windows user profile is suitable when
it inherits that protection. Keep both the tool copies and generated
fixtures there. WSL file modes alone do not provide that protection on
a default Windows drive mount.
[File permissions for WSL](https://learn.microsoft.com/en-us/windows/wsl/file-permissions)

Run the replay from `Build/Archives/UnixCompress` in the checkout. The
replay verifies all six executable or library digests before creating
its output directory. Version checks and replay calls use private
copies of the verified bytes, including Windows tar.

## Obtain the native tools

The producer is Ubuntu Noble amd64 package `ncompress=5.0-1`.
Acquire the package through Ubuntu's authenticated apt metadata, verify
its SHA-256, and extract it in the scratch directory. This does not
install the package.

```bash
# Set scratch to the WSL path of your protected Windows directory.
cd "$scratch" &&
apt-get download ncompress=5.0-1 &&
printf '%s  %s\n' 8e638763214a1a3cb9bb0ccbfeef1f9f2a09e6179b629dc18621cad3320265eb ncompress_5.0-1_amd64.deb |
    sha256sum --strict -c - &&
dpkg-deb -x ncompress_5.0-1_amd64.deb tools
```

Use the official `7z2606-linux-x64.tar.xz` release with SHA-256
`2b539cf067b2ad48e1baa5093dbaa8818b73542d1222a0ffde9dc5f2922ea62e`.
Extract `7zz` to `tools/7zip/` in the same scratch directory.
[7-Zip downloads](https://www.7-zip.org/download.html)

| Tool | Edition | SHA-256 |
| --- | --- | --- |
| ncompress | Ubuntu 5.0-1 amd64 | `20b908229ab9c83f9c188103e056dc0ec4af6ed854470401fa8d9e7d87e27648` |
| GNU gzip | 1.12 | `afea077ce127d4fa9ad410d3066ba2b54dea19c0b44f04adf56c72d5f7b7a9bb` |
| 7-Zip | Linux x64 26.06 | `f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5` |
| libarchive | Ubuntu 3.7.2-2ubuntu0.9 amd64, raw C API | `2d8605282b26359a0994017373bff09fc7c9a6ed9ab7e1a4fd980b8ffcf1cd40` |
| GNU tar | 1.35 | `3ee2c3c0b4dd9aacebfd2f0fbae44bad36348203acff78a44888dd58c05f811c` |
| Windows bsdtar | libarchive 3.8.9 | `a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e` |

The Windows oracle is the Microsoft-signed `%SystemRoot%\System32\tar.exe`
from x64 Windows 11 26H2 build 26300.9974 (KB5132061). Its component
product version is `10.0.26100.9711`. Copy the executable from that
serviced Windows installation or a matching image to a WSL-visible path
and pass it with `--windows-bsdtar` when the default system file differs.
The digest above is authoritative for the replay.
[Microsoft update KB5132061](https://support.microsoft.com/en-us/servicing/os/windows-11/2026/11/kb5132061-windows-11-24h2-25h2-26h2-security-update)

The pinned GNU gzip, GNU tar and libarchive builds come from authenticated
Ubuntu Noble amd64 packages. The package checksums are

| Package | SHA-256 |
| --- | --- |
| `gzip=1.12-1ubuntu3.2` | `4067522fbffe22672e4cf683bfc32e4a304bc872cf76f10049ab36d1a9eedb91` |
| `tar=1.35+dfsg-3ubuntu0.4` | `fdf41a87936824e50c8ac11b0b22d1395aeb0754feef2dae5575b5d5a93793ec` |
| `libarchive13t64=3.7.2-2ubuntu0.9` | `b4e618d2237da9b00b88947113ebad8f93134f07f670a2df59cc5201c6c4307f` |

If a default tool is missing or has a different digest, download its revision
with `apt-get download`, verify the package checksums, and unpack them
with `dpkg-deb -x` into scratch. Pass the extracted `usr/bin/gzip` with
`--gzip`, `usr/bin/tar` with `--gnu-tar`, or
`usr/lib/x86_64-linux-gnu/libarchive.so.13.7.2` with `--libarchive`.

The gzip and ncompress tools have historical lineage. Exact 7-Zip
validation provides a separate reader family for the LZW rules.
Libarchive's raw reader independently qualifies the native block
profile and records its disagreements on unusual hand-authored
controls. Windows bsdtar provides the direct TAR wrapper check.
[ncompress project history](https://vapier.github.io/ncompress/)

## Reproduce the evidence

From the checkout root, use the same absolute scratch path as above.

```bash
out="$scratch/reviewed-replay"

cd Build/Archives/UnixCompress &&
python3 -B replay.py --ncompress "$scratch/tools/usr/bin/compress" \
    --seven-zip "$scratch/tools/7zip/7zz" --output "$out" &&
cmp evidence/SHA256SUMS "$out/SHA256SUMS" &&
cmp evidence/observations.json "$out/observations.json" &&
(cd "$out" && sha256sum --strict --check --quiet SHA256SUMS)
```

All other tool paths have defaults for the observed WSL environment.
Use `--help` for path overrides. The output path must be new.

- `fixtures/` contains the exact encoded witnesses and controls.
- `plaintext/` contains known authored or original bytes where available.
  Some intentionally ambiguous or rejected inputs still have authored
  plaintext. Their oracle outcomes identify any mismatch.
- `observations.json` maps every case to source, encoded and plaintext
  hashes, exit status, output length and output hash for each reader.
  For subprocesses, `exit` records the process exit code. The ncompress
  replay requires its native rejection diagnostic for nonzero exits.
  For the in-process libarchive reader, `exit` records the API status,
  with header EOF normalized to `0` and `-100` reserved for failure to
  select the compress filter after a successful open. An out-of-memory
  error stops the replay. `matchesExpected` compares the
  emitted bytes independently of status and is `null` when no plaintext
  is supplied. Inspect both fields to assess a reader's result.
  In that file, `wireTrace` records absolute file bit positions in
  tuples of event, old width, bit position before padding, aligned
  bit position, and consumed code count. The trace inspects wire
  layout and never reconstructs dictionary output.
- `SHA256SUMS` records the full archive/plaintext inventory. The frozen
  manifest SHA-256 is
  `f09e68ccc3d2e60390296ce527433d4effceca1503cf9819560af807d186bd2e`.

The same manifest and observations were reproduced in a newly created
directory with a restrictive umask and inherited `TAR_OPTIONS`,
`GZIP` and `POSIXLY_CORRECT` settings. The replay sanitizes those
variables for native calls.
