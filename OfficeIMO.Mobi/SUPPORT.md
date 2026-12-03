# Mobipocket, PalmDOC and Kindle support

| Source or output | Supported profile |
| --- | --- |
| PalmDOC | A Palm `TEXt/REAd` record database. Reads literal Windows-1252 text and preserves line boundaries. Additional bookmark records are reported as omitted. |
| MOBI and AZW | Unencrypted `BOOK/MOBI` versions 1 through 7 with UTF-8 or Windows-1252 text, EXTH metadata, raster resources, embedded index navigation and `filepos` links. |
| AZW3 / KF8 | Unencrypted standalone or dual-format KF8 with skeleton, fragment and navigation indexes, inline raster images and Kindle position links. Dual-format imports resolve raster images from the shared legacy records. Separate CSS, SVG and font flows and fixed-layout positioning are reported as lost. |
| Compression | Stored records and PalmDOC compression. The import refuses HUFF/CDIC compression with a `NotSupportedException`. |
| DRM | Encrypted MOBI and Kindle inputs are refused before extracting text, including an encrypted section of a dual-format book. |
| Import output | Reflowable EPUB with metadata, embedded raster cover, contents and declared page progression. PDF, standalone HTML and Markdown use the shared publication projection and report destination losses, including left-to-right or right-to-left page progression. |

The reader admits at most 64 MiB of input, 16,384 Palm database records,
16 MiB of decompressed text and 4,096 bytes per decompressed text record.
PalmDOC text whose XML escapes would exceed the 64 MiB XHTML entry limit
is rejected with an explicit chapter-size diagnostic.
The parser also bounds EXTH items, index records and labels, Kindle
fragments, and HTML nesting. Image loads are restricted to records in the
source publication. With no first-image pointer, a standalone KF8 import can
recover a unique contiguous raster range matching its declared resource count.
The conversion reports that inference. External links are kept where supported. Absolute-only
Kindle navigation opens the identified chapter and reports the approximation.
The reader reports source text positions it can only place at a nearby anchor.
Explicitly hidden markup is omitted with a conversion diagnostic. EPUB retains its link targets as empty anchors.

## AZW3 export

The writer emits an unencrypted standalone KF8 book with PalmDOC-compressed
UTF-8 text, one skeleton and fragment per chapter, NCX navigation, Kindle
position links and FDST stylesheet flows. EXTH carries the title, ordered
authors, language and raster cover metadata. A generated JPEG cover thumbnail
fits within 160 × 240 pixels. Books use the personal-document classification
with no ASIN.

The reflowable profile retains supported XHTML, PNG, JPEG and GIF images,
bounded CSS and local TrueType or OpenType fonts referenced from CSS. CSS URLs
resolve against the owning EPUB entry. The writer maps common `overflow-wrap`
values to KF8's `word-wrap`. External assets are omitted and never fetched. The conversion reports unsupported CSS, missing targets, scripts,
SVG, synchronized media overlays, page lists, landmarks and layout changes.
A simple SVG wrapper around one local raster image can retain that image.
Fixed-layout pages are projected as reflowable chapters. Encryption that
requires decryption is refused. The stream overload reads recognized EPUB font
obfuscation through the EPUB loader.

Output is bounded to 64 MiB total, 16 MiB expanded text and CSS, 1,000
chapters, 255 stylesheet flows and 2,000 resource records. The EPUB stream
overload also applies the EPUB reader's chapter and resource budgets and rejects
chapter extraction truncated by those budgets.
`MobiReader` reopens the emitted book's text, metadata, cover and navigation.
Its separate-flow import limitation still applies to exported styles and fonts.

MOBI 1–7 writing, KFX, dictionaries and DRM remain outside the support
profile. The binary writer follows the
[Mobipocket format description](https://wiki.mobileread.com/wiki/MOBI) and
[PalmDOC format description](https://wiki.mobileread.com/wiki/PalmDOC).
The independently generated reader fixtures use Calibre.

### Optional interop check

With Calibre's command-line programs on the path, run the optional
evidence script from the repository root. Use a new directory for its output.

```powershell
officeimo convert source.epub book.azw3
./Build/Test-Azw3Interop.ps1 -Azw3Path ./book.azw3 -EvidenceDirectory ./azw3-evidence
```

Pass `-CalibreDirectory` if the Calibre commands are outside the path. On
macOS they are in `calibre.app/Contents/MacOS`. The script saves metadata,
the conversion log, SHA-256 hashes and the reopened EPUB.

Compare the re-opened EPUB with the source for text, navigation, cover, images,
styles and fonts. Kindle Previewer and physical Kindle acceptance are tracked
in the [ebook roadmap](../Docs/ROADMAP.md#ebook-conversion-and-reader-delivery).
Calibre and Kindle Previewer are optional verification tools.
