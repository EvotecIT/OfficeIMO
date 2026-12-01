# ZIP Zstandard writer replay

The producer writes original synthetic content through the public
`ZipArchiveWriter` API to nonseekable staged and direct destinations.
Each archive contains a UTF-8 name, Stored and Deflate members alongside
method 93, and both forms of empty file. The replay checks local and
central fields, ZIP CRC-32, signed descriptor sizes, and the exact boundary
of each checksummed Zstandard frame.

Run from the repository root with .NET 10, Python, CPython 3.14 or newer,
7-Zip, bsdtar with Zstandard support, and the Zstandard CLI. The replay accepts
explicit executable paths for all four independent tools.

```sh
dotnet build Build/Archives/ZipZstandardWriting/ZipWriterReplay.csproj -c Release --artifacts-path /tmp/officeimo-zip-zstd
dotnet /tmp/officeimo-zip-zstd/bin/ZipWriterReplay/release/ZipWriterReplay.dll /tmp/officeimo-zip-zstd/cases
python3 -B Build/Archives/ZipZstandardWriting/replay.py /tmp/officeimo-zip-zstd/cases
```

The classic cases verify all member bytes with CPython, 7-Zip and bsdtar.
The Zstandard CLI independently verifies each packed frame. The replay
writes the archive and packed SHA-256 values, framing fields, and successful
oracle observations to `evidence.json` in the output directory.

Pass `--zip64` to both the producer and the replay for the additional
4 GiB decoded-size cases. The producer streams synthetic zeros and retains
only the compressed archives. The replay checks ZIP64 member extras and
24-byte signed descriptors. CPython streams the members for exact size and
SHA-256, 7-Zip checks archive integrity, and the Zstandard CLI checks the
frames. The physical archive offsets stay below the ZIP32 boundary.
