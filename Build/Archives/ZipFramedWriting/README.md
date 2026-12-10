# ZIP bzip2 and Zstandard writer replay

The producer writes original synthetic content through the public
`ArchiveWriter` API (`ArchiveFormat.Zip` with `ZipArchiveWriterOptions`) to nonseekable staged and direct destinations.
Each archive contains a UTF-8 name, Stored and Deflate members alongside
the selected method, and both forms of empty file. The replay checks local
and central fields, ZIP CRC-32, signed descriptor sizes, and exact
compressed stream boundaries.

Run from the repository root with .NET 10, Python, 7-Zip and bsdtar. Zstandard
also uses the Zstandard CLI and a CPython 3.14 or newer ZIP reader. The bzip2
replay uses the running Python and Info-ZIP UnZip built with bzip2 support.
The replay accepts explicit tool paths and requires Python assertions.

```sh
dotnet build Build/Archives/ZipFramedWriting/ZipWriterReplay.csproj -c Release --artifacts-path /tmp/officeimo-zip-write
dotnet /tmp/officeimo-zip-write/bin/ZipWriterReplay/release/ZipWriterReplay.dll /tmp/officeimo-zip-write/zstd
python3 -B Build/Archives/ZipFramedWriting/replay.py /tmp/officeimo-zip-write/zstd
dotnet /tmp/officeimo-zip-write/bin/ZipWriterReplay/release/ZipWriterReplay.dll /tmp/officeimo-zip-write/bzip2 --bzip2
python3 -B Build/Archives/ZipFramedWriting/replay.py /tmp/officeimo-zip-write/bzip2 --bzip2
```

The classic cases verify all member bytes with CPython, 7-Zip and bsdtar.
The Zstandard CLI independently verifies each packed frame. For bzip2,
Info-ZIP verifies all member bytes and Python's standalone decoder checks
exact end of stream with no unused bytes. The replay writes the archive
and packed SHA-256 values, framing fields, and successful oracle
observations to `evidence.json` in the output directory.

Pass `--zip64` to both the producer and the replay for the additional
4 GiB decoded-size cases. The producer streams synthetic zeros and retains
only the compressed archives. The replay checks ZIP64 member extras and
24-byte signed descriptors. CPython streams the members for exact size and
SHA-256 and 7-Zip checks archive integrity. The selected codec is verified
independently. The physical archive offsets stay below the ZIP32 boundary.
