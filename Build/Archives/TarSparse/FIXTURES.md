# GNU PAX sparse TAR fixtures

The [wire specification](TAR-SPARSE-WIRE.md) documents the GNU PAX 0.0, 0.1 and 1.0 layouts. The replay creates real holes on a filesystem that supports `SEEK_DATA` and `SEEK_HOLE`. It also builds small synthetic archives that distinguish logical size, stored regions, map padding and the next member's position.

GNU tar 1.35 produced the native cases. GNU tar and Windows bsdtar 3.8.9 independently listed and extracted the original and normalized native archives. The portable manifest records all 93 replay archives. A second run reproduced all 93 hashes and the recorded observations from 695 native tool calls. The smaller [test fixture set](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentTarSparse) contains the cases exercised by the managed suite.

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

The portable replay wraps the normalized `native-1.0-seek.tar` with GNU gzip 1.12 at level 9 and writes `native-1.0-seek.tar.gz` (SHA-256 `4c13596e8e5702941cd3f06b6eb891478a0929c0dec50f61a4e791b4be6a4adc`). Reproduce the managed fixture `native-1.0-wrapped.tar.gz` by running `/usr/bin/gzip -n -6 -c native-1.0-seek.tar > native-1.0-wrapped.tar.gz` with the same tool. Its SHA-256 is `77fcbe332123c5b1ae64b42c08efb6bb769e34d1479dc585a287cd2b0a34b168`. Both gzip files expand to the same 30,720-byte TAR.

The version controls use one major and one minor record to declare 2.0, 1.1 or 1.2. The supplemental 1.2 control starts from `hand-1.0-leading-zero-number.tar`. Both tools list the member and tail. GNU tar exits successfully, and Windows bsdtar reports an unrecognized sparse format and exits with an error.

The supplemental replay reconstructs the single-version control from the
portable corpus, checks its retained SHA-256, and verifies both native
listings. It also checks the name-order and deletion controls. Both replay
scripts clear `TAR_OPTIONS` before invoking the native tools. Both tools use
`GNU.sparse.name` for conflicting per-file names in both tested record orders. Windows bsdtar accepts empty
sparse attribute deletions on dense members. GNU tar emits the same dense
bytes and reports a malformed sparse attribute.

The 0.1 extent controls cover empty repeated fields, a pair cleared by
empty records, and a competing pair that still has values. The 1.0
controls use the in-body map with both extra extent fields cleared or
the offset cleared and the length still set. Windows bsdtar returns
the same sparse member in each case. GNU tar returns the same bytes
and reports the extra or empty extent fields. The managed reader
accepts the cleared fields and rejects a remaining active extent field.

```bash
python3 Build/Archives/TarSparse/replay_pax_controls.py \
  --gnu-tar /usr/bin/tar \
  --bsdtar /mnt/c/Windows/System32/tar.exe \
  --replay /mnt/d/Dev/Scratch/tar-sparse-replay \
  --output /mnt/d/Dev/Scratch/tar-sparse-pax-controls
```
