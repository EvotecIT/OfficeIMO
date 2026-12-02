Info-ZIP wrote `harbour.cbz` with three independently encoded PNGs
and a ComicInfo sidecar. The archive stores page10 first, then the
cover and page2. The page canvases are 100×150, 120×160 and 144×180.

Python's standard-library `tarfile` wrote the same payloads to `harbour.cbt` in
USTAR format, in the order `page10.png`, `ComicInfo.xml`, `cover.png`, `page2.png`.
The producer used `TarInfo` records with mode `0644`, numeric owner/group zero
and time zero. Its SHA-256 is `e36a1382d526b40b9ba348eca0d9fe954f1188b25189aca53dd8f0af0d4b52fa`.
`harbour-linked.cbt` uses the same TAR profile and appends `page3.png` as a hard
link to `page2.png`. Its SHA-256 is `d18c93ecfba620835a415ad80f398c7053b8a6c20dbcaf60eae9ae58dba511a0`.

7-Zip 26.06 (arm64 macOS) wrote `harbour.cb7` from those same four source
files with `7zz a -t7z -m0=LZMA2 -ms=on -mhc=on -mmt=off -mtm=off harbour.cb7 .`.
It uses one solid LZMA2 folder and reports no additional filters.

RARLAB RAR 7.23 (arm64 macOS) wrote `harbour.cbr` with
`rar a -ma5 -m0 harbour.cbr ComicInfo.xml cover.png page10.png page2.png`.
All members are stored at the root. The producer's `rar t harbour.cbr` passed.

Linux RAR 6.24 wrote the same four members to `harbour-legacy.cbr` with
`rar a -cfg- -idq -ep1 -ma4 -m0 -s- -ts- harbour-legacy.cbr page10.png ComicInfo.xml cover.png page2.png`.
The source files had mode `0644` and modification time 1577836800 in UTC.
`harbour-legacy-compressed.cbr` uses `-m5` with the same inputs and tests
rejection of compressed legacy page members. Windows bsdtar extracted every
member of both archives byte for byte against the original CBZ.
The stored and compressed archives have SHA-256
`cecde9903585708ecc655bcb3ee2f3c441dd049325efbe0466ba0b1486f08ba6` and
`4233b70ed0c54859528af1d4d60af13ed2071445ece32e7fb52e30f83a38d9a8`, respectively.

[RARLAB's fixture manifest](rar5-provenance.json) records the stored and
compressed CBR commands, producer version and SHA-256 checksums. To regenerate
the RAR samples, run `Build/Generate-Rar5Fixtures.py` with paths to the official
RAR executables.

`sparse-page.cbt` is a gzip-wrapped PAX 1.0 GNU tar 1.35 archive with one authored
1 by 1 PNG. The PNG has a 16 KiB zero-filled ancillary chunk and was written
with a filesystem hole before packaging with `--sparse --sparse-version=1.0
--hole-detection=seek`. GNU tar extraction returned the original 16,465 bytes
with SHA-256 `6c9022bd01290cb9be7fbf00d93cc3405cf9e57f696285fa83eeca7bc3bccc76`.
The CBT fixture SHA-256 is `c5c56886523eb1cd6dc6ec30fd28230a67f87e75399cca2d2c9b8746463c377b`.
