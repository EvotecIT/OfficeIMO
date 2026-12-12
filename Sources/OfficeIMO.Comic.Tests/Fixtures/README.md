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

7-Zip 26.06 on Linux wrote `harbour-aes.cbz` with
`7zz a -tzip -mem=AES256 -pofficeimo-fixture-comic` and `harbour-aes.cb7`
with `7zz a -t7z -m0=lzma2 -mhe=on -mhc=off -pofficeimo-fixture-comic`.
Both used the original four Harbour files, in the order `ComicInfo.xml`,
`cover.png`, `page2.png` and `page10.png`. Native extraction of every
member matched the original CBZ byte for byte. The frozen SHA-256 values are
`0628c4f52a28c5c84797f7dbef03cf09440e41ea5075473fddfe0a183ced7179` for CBZ
and `88f56ca4582042b7ab444e3e4c9b89d43a324fda39ad3e4ea380d6fccc39ba04` for CB7.

`harbour-aes-content-marker.cb7` and `text-aes-content-marker.7z` retain
the encrypted file tables and encrypted member streams from Linux 7-Zip
26.06. The first uses `harbour-aes.cb7` as its source. Create the second
source with the same synthetic password and a single text member.

    printf '%s\n' 'No image pages are present in this archive.' >plain.txt
    7zz a -t7z -m0=LZMA2 -ms=off -mhe=on -mhc=off -mtm=off -mta=off -mtc=off -pofficeimo-fixture-comic text-header.7z plain.txt

In each source, insert the ASCII bytes
`Inert archive text %PDF- inside unused packed area.` followed by LF
immediately before the encrypted file-table stream. Increase the outer
encoded header's PackPos and the start header's NextHeaderOffset by the
inserted length. Recompute the start header's NextHeaderSize,
NextHeaderCRC and StartHeaderCRC. The ordinary member streams and the
encrypted file table stay byte-identical. The literal marker occurs at
byte 547 of the comic and at byte 99 of the text-only control.

The frozen archive hashes are
`13c31577d2cc2907bc1ae0117746b43346ebb392fed652780e2d8c20784ae7e0` and
`32992bb74093fafd831c554540efe3e84bc8a00f5439d13e935b1f584dbc4618`,
respectively. Both 7-Zip and OfficeIMO.Tool extracted every member
byte for byte. 7-Zip refused to list either file table with a missing
or incorrect password. [7z format description](https://raw.githubusercontent.com/ip7z/7zip/26.06/DOC/7zFormat.txt)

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

The four `light` archives contain original RGB gradients in `sheet2.png`
and `sheet10.png` and an 8-pixel-wide thumbnail in `.cache/preview.png`.
The root ComicInfo assigns Dawn to the first page and Noon and the cover
to the second. The expected digests come from the original PNGs before
archiving. The ZIP, TAR and 7z containers were generated with 7-Zip.
The stored RAR5 fixture was assembled from the published RAR5 block
layout and verified independently with 7-Zip.
