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

[RARLAB's fixture manifest](rar5-provenance.json) records the stored and
compressed CBR commands, producer version and SHA-256 checksums. To regenerate
the RAR samples, run `Build/Generate-Rar5Fixtures.py` with paths to the official
RAR executables.
