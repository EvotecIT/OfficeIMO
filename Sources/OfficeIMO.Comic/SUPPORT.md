# Comic archive support

| Source or output | Supported profile |
| --- | --- |
| CBZ | Verified ZIP with JPEG, PNG, GIF or WebP pages, ordered by filename with numeric runs sorted as numbers. A source password opens qualified WinZip AES pages. |
| CBT | Regular page images and root ComicInfo from TAR, plain or wrapped in gzip, Zstandard, xz or lzip. The same numeric page order and raster profile apply. A selected page or ComicInfo member that is a TAR link or special file fails the conversion. |
| CB7 | 7z with Copy, LZMA or LZMA2, including solid folders. A source password opens qualified 7z AES pages. Uses the same page order and raster profile as CBZ. See the [7z profile](../OfficeIMO.Archives/SUPPORT.md#7z-reading). |
| ComicInfo | Root `ComicInfo.xml` with title, contributors, publication fields, series, language, Web source, cover and page bookmarks. Page indices refer to the numeric filename order. The first readable page becomes the cover when none is declared. |
| EPUB | EPUB 3 fixed-layout spine with one image per viewport, page bookmarks and cover metadata. |
| PDF | The EPUB renderer uses each viewport as a page. Image decoding and output fidelity follow the PDF renderer's supported profile. |
| HTML and Markdown | Standalone image and bookmark projection. Markdown carries the pictures and publication fields in YAML front matter. |
| CBR | RAR5 with stored or version-0 compressed pages and ComicInfo, including unencrypted solid groups. A source password admits the qualified standalone RAR5 AES-256 profile. [Legacy RAR](../OfficeIMO.Archives/SUPPORT.md#legacy-rar-reading) supports stored pages and ComicInfo in a single volume. `ComicDocument.LoadRar5Volumes` and `ComicWriter.ExportRar5VolumesAsCbz` accept explicitly ordered streams for split archives. A ZIP or 7z named `.cbr` uses its actual container. See [RAR5 reading](../OfficeIMO.Archives/SUPPORT.md#rar5-reading). |
| CBZ export | Writes supported comic pages in numeric filename order, keeping their paths and exact encoded image bytes. Valid root ComicInfo is copied byte for byte. An invalid page fails the export. The report records invalid ComicInfo and omitted files, including dot-prefixed files and directories and files under `__MACOSX/`. `LossPolicy = OfficeLossPolicy.Fail` on `ComicCbzExportOptions` rejects reported omissions before writing. |

Page numbering and ComicInfo indices exclude images in dot-prefixed directories and `__MACOSX` folders at any depth.

Set `ComicLoadOptions.Password` for `ComicDocument.Load`, set `ComicCbzExportOptions.Password` for
`ComicWriter.ExportCbz`, set `ReaderOptions.OpenPassword` for Reader, or set
`OfficeConversionOptions.SourcePassword` for comic conversion. Reader classifies
missing credentials as `password-required` and rejected credentials as
`invalid-password`. A successful CBZ export contains the verified page bytes.

The reader admits at most 128 MiB of compressed input, 2,000 archive entries,
16 MiB per entry, 120 MiB of expanded data (including solid-folder siblings for CB7), 1,000 page images and
40 million pixels per image. ComicInfo XML is limited to 256 KiB and 16 nesting
levels. Archive paths are limited to 16 segments. Nested archives are outside
the read profile.

Raster formats may have animation, transparency or other features the
destination renderer cannot preserve. The reader imports the page artwork
and does not infer panel boundaries or run OCR.

CBT, CB7 and RAR-backed CBR export use private disk staging and validate the completed ZIP before
publication. It retains at most one encoded page at a time for raster validation.
The caller can raise the input and output byte limits without changing the per-page,
page-count, path, or metadata limits. The expanded data allowance is the largest of
120 MiB and the configured input and output limits. Compressed CBT may also stage the decoded
TAR with a bounded allowance for headers and padding. The .NET and CLI file routes
publish by atomic move. A cancelled or corrupt conversion leaves an existing file
intact and publishes no new file. Caller-owned streams receive a verified copy after
the final cancellation check. A write error during that copy is subject to the
destination stream's own rollback behavior.

CBZ and ZIP-backed CBR input stage up to 128 MiB in memory or a lower
caller-provided limit.

Python's TAR writer, Info-ZIP, 7-Zip and RAR supplied the independent [comic fixtures](../OfficeIMO.Comic.Tests/Fixtures/README.md). ComicInfo fields follow the [Anansi schema](https://anansi-project.github.io/docs/comicinfo/schemas/v2.0).
