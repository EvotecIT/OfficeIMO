Calibre 9.19.0 wrote all four Harbour Signal fixtures from the same original
EPUB. The versions are standalone MOBI, PalmDOC PDB, standalone AZW3, and a
MOBI with both legacy and KF8 sections. The source uses a cover, one inline
image, contents and a link between two sections.

`harbour-empty-style.azw3` starts from the Calibre AZW3. The opening chapter
includes whitespace-only and self-closing styles, SVG CDATA, links to two empty styles
and an empty emphasis element before a UTF-8 text link target. The modified
ranges keep their original lengths and Kindle fragment offsets. The text
record is stored uncompressed.

## Paper Observatory

Both files contain the original [Paper Observatory source](KindleGenSource/),
licensed under the [repository MIT license](../../../LICENSE). The embedded
[OfficeIMO Baseline Sans Regular](../../OfficeIMO.TestAssets/Fonts/README.md)
font is a Carlito subset under the [SIL Open Font License 1.1](../../OfficeIMO.TestAssets/Fonts/OFL-Carlito.txt).
Copy that TTF into the source directory before running either producer.
The files are the producers' unmodified outputs.

| Fixture | Producer and command from the source directory | Coverage | SHA-256 |
| --- | --- | --- | --- |
| `paper-observatory-huff.mobi` | [Amazon KindleGen for Linux](https://archive.org/details/kindlegen2.9) 2.9 build 1028-0897292, `kindlegen book.opf -c2 -dont_append_source -o paper-observatory-huff.mobi` | Dual MOBI/KF8, HUFF/CDIC with two CDIC records per section, CSS and SVG flows, zlib FONT, fixed layout, 640×480 and RTL | `d7996cd6d15cfb5d2fea4c375f0d3653f183750cc3554e1e9d12d451567a3604` |
| `paper-observatory-calibre.azw3` | [Calibre](https://calibre-ebook.com/) 7.6.0 (Ubuntu 24.04), `ebook-convert book.opf paper-observatory-calibre.azw3` | Standalone KF8, PalmDOC text, CSS and SVG flows, zlib and XOR FONT with a 20-byte key | `a9f6f3cebafea3af278445f8281932265211bb25497a8800c32b795dad7983e9` |
