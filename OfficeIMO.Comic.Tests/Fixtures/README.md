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

Linux RAR 7.23 wrote `harbour-rar5-encrypted.cbr` with encrypted headers
and stored, non-solid members. The synthetic password is `officeimo-fixture-comic`.

    rar a -cfg- -inul -ep -ts- -qo- -s- -htc -m0 -hpofficeimo-fixture-comic harbour-rar5-encrypted.cbr page10.png ComicInfo.xml cover.png page2.png

The frozen archive is 2,078 bytes with SHA-256
`d07960c294448f5b698d3d177782054df9c5f90b96e90dc1ee4d977fd34e504b`.
UNRAR 7.23 and 7-Zip 26.06 independently extracted all four members byte for
byte against `harbour.cbz`. Both refused missing and incorrect credentials.
A new producer run uses fresh salts and IVs.

[RARLAB's fixture manifest](rar5-provenance.json) records the stored and
compressed CBR commands, producer version and SHA-256 checksums. To regenerate
the RAR samples, run `Build/Generate-Rar5Fixtures.py` with paths to the official
RAR executables.
