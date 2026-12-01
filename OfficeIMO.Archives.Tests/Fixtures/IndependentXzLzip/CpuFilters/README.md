# XZ CPU filter fixtures

The inputs are inert synthetic bytes. The retained archives come from the independent XZ filter qualification, which used XZ Utils 5.8.4 to encode the filters and build the native layers. XZ Utils and 7-Zip 26.06 both decoded the positive fixtures to the exact originals and rejected the malformed fixtures. The five other architecture samples are valid XZ files whose filters OfficeIMO reports as unsupported.

- Starts, alignment and reset: x86 empty, explicit zero, nonzero and near-wrap starts, ARM and ARM64 aligned starts near wrap, branch bytes split at XZ Block or LZMA2 chunk boundaries, and a padded pair of concatenated Streams.
- Chains: x86 and Delta in both orders, x86 with two Delta distances, and two- and three-stage CPU chains. The original bytes for each chain are in `filter-chain.bin` or `multiple-bcj.bin`.
- Integrity: CRC32, CRC64, SHA-256 and no Check, along with a CRC32 over the intermediate bytes, invalid sizes and Index records, and distinct invalid filter properties and order.
- TAR: `mixed-cpus.tar.xz` wraps an original USTAR archive with x86, ARM and ARM64 Blocks followed by LZMA2 alone on the TAR zero records. Its three members are `x86.bin`, `arm.bin` and `arm64.bin`.

Run `sha256sum --check SHA256SUMS` here to check the retained fixture bytes. Use `xz -t` and `7zz t` on each archive for native checks. Use `xz -dc` or `7zz x -so` to compare successful outputs to their original samples. XZ Utils 5.8.4 supports every filter named in this corpus. The wire fields follow the published XZ container specification. [XZ file-format specification](https://tukaani.org/xz/xz-file-format.txt)

## Large streaming witness

`stage-boundaries.bin.xz` was produced separately with XZ Utils 5.8.4. The five synthetic CALL instructions start at offsets 8190, 16381, 65534, 131069 and 149995. Decoding the Delta stage feeds some instructions to x86 in separate writes. The last instruction ends exactly at the Block boundary.

```sh
python3 - <<'PY'
from pathlib import Path

data = bytearray(b"\x90" * 150_000)
for offset in (8190, 16381, 65534, 131069, 149995):
    data[offset:offset + 5] = bytes.fromhex("e802000000")
Path("stage-boundaries.bin").write_bytes(data)
PY
xz --keep --threads=1 --check=crc32 --x86=start=5 --delta=dist=7 --lzma2=dict=4KiB stage-boundaries.bin
xz -dc stage-boundaries.bin.xz | cmp stage-boundaries.bin -
7zz x -so stage-boundaries.bin.xz | cmp stage-boundaries.bin -
```

Both tools produced 150,000 bytes with SHA-256 `a2c874ed6a3dcc81be3788b41474de7ce277df9e591a9ca1c80e56c25532b4ed`.
