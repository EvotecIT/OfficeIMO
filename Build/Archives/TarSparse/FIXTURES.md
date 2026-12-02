# GNU PAX sparse TAR fixtures

The [wire specification](TAR-SPARSE-WIRE.md) documents the GNU PAX 0.0, 0.1 and 1.0 layouts. The replay creates real holes on a filesystem that supports `SEEK_DATA` and `SEEK_HOLE`. It also builds small synthetic archives that distinguish logical size, stored regions, map padding and the next member's position.

GNU tar 1.35 produced the native cases. GNU tar and Windows bsdtar 3.8.9 independently listed and extracted the original and normalized native archives. The portable manifest records all 93 replay archives. A second run reproduced all 93 hashes and the recorded observations from 695 native tool calls. The smaller [test fixture set](../../../OfficeIMO.Archives.Tests/Fixtures/IndependentTarSparse) contains the cases exercised by the managed suite.

Run the replay from WSL with Python 3.10 or later, the two recorded TAR builds, and GNU gzip 1.12 at `/usr/bin/gzip`. Give the replay a new output directory on a drive visible to both TAR tools. The source files with holes are created under `/tmp` by default. The native seek case requires `docs/islands.bin` to report three separate 4,096-byte data extents at offsets 4,096, 16,384 and 24,576, including the explicitly written zero extent. If `/tmp` reports a different allocation, add `--source-work /path/on/linux-filesystem` with an existing directory on a mount that reports those extents. Keep `--output` on the drive visible to both tools.

```bash
python3 Build/Archives/TarSparse/replay.py \
  --gnu-tar /usr/bin/tar \
  --bsdtar /mnt/c/Windows/System32/tar.exe \
  --output /mnt/d/Dev/Scratch/tar-sparse-replay &&
python3 Build/Archives/TarSparse/verify_manifest.py /mnt/d/Dev/Scratch/tar-sparse-replay &&
cmp Build/Archives/TarSparse/evidence/SHA256SUMS /mnt/d/Dev/Scratch/tar-sparse-replay/SHA256SUMS &&
cmp Build/Archives/TarSparse/evidence/observations.json /mnt/d/Dev/Scratch/tar-sparse-replay/observations.json
```

The UTF-8 name control was compared using the extracted disk files from both tools and GNU tar's stdout. Windows bsdtar's console name conversion affected its stdout selection. Libarchive also preserves the declared final hole without an EOF sentinel, and reads a fully sparse file with a zero-entry map. Output lengths and hashes distinguish those results from the GNU tar observations.

In synthetic observations, `map` describes the reference regions used to reconstruct the expected member bytes. `exact` reports whether a tool produced those bytes. The duplicate-map control records both encoded PAX maps under `description_kwargs.properties`.

The test-only gzip fixture wraps the normalized `native-1.0-seek.tar` bytes with `/usr/bin/gzip -n -9`. The `hand-1.2-unknown-single-version.tar` control changes the single `GNU.sparse.minor` value from `0` to `2` in `hand-1.0-leading-zero-number.tar`. Both tools listed the member and tail. GNU tar exited successfully, and Windows bsdtar reported an unrecognized sparse format and exited with an error. The distinct repeated-version control remains a malformed PAX header.

The supplemental replay reconstructs the single-version control from the
portable corpus, checks its retained SHA-256, and verifies both native
listings. It also checks the name-order and deletion controls. Both replay
scripts clear `TAR_OPTIONS` before invoking the native tools. Both tools use
`GNU.sparse.name` for conflicting per-file names in both tested record orders. Windows bsdtar accepts empty
sparse attribute deletions on dense members. GNU tar emits the same dense
bytes and reports a malformed sparse attribute.

```bash
python3 Build/Archives/TarSparse/replay_pax_controls.py \
  --gnu-tar /usr/bin/tar \
  --bsdtar /mnt/c/Windows/System32/tar.exe \
  --replay /mnt/d/Dev/Scratch/tar-sparse-replay \
  --output /mnt/d/Dev/Scratch/tar-sparse-pax-controls
```
