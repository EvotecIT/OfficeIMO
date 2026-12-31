# Other formats

This area covers XPS, DjVu, CHM, dBASE files, old word processor and spreadsheet files, and formats OfficeIMO doesn't read yet. Current limits are in the support pages for [XPS](../../Sources/OfficeIMO.Xps/SUPPORT.md), [DjVu](../../Sources/OfficeIMO.DjVu/SUPPORT.md) and [CHM](../../Sources/OfficeIMO.Chm/SUPPORT.md), the [Word guide](../officeimo.word-guide.md#profile-coverage) and the [Excel guide](../officeimo.excel-guide.md#profile-coverage).

## XPS and OpenXPS

- **More source applications**: Read and compare OpenXPS files and a wider set of Microsoft XPS files from independent applications, beyond the Ecma document, WPF, Ghostscript and generated files tested today.
- **Line ends and gradients**: Check line caps on degenerate and mixed segments, repeating radial gradients and SVG focal gradients in more viewers, where those disagree with each other or with the specification.
- **Image colors**: Apply ICC profiles in BMP, GIF and JPEG 2000 pictures and PNG gamma and chromaticities, and add a verified default profile for CMYK images, which need an explicit ICC profile today.
- **TIFF images**: Check uncompressed CCITT, older JPEG-in-TIFF layouts, twelve-bit CMYK, sixteen-bit and lossless arithmetic JPEG TIFF files with independent encoders and decoders.
- **Metadata of very large photos**: Write metadata set on `OfficeRasterEncodingOptions` into 48-megapixel PNG, WebP and TIFF files. Those files are saved at full size without it, and JPEG files with it.
- **JPEG XR images**: Extend images with many channels or interleaved alpha beyond the [current sample formats](../../Sources/OfficeIMO.Xps/SUPPORT.md#jpeg-xr-image-resources).
- **Document structure**: Check interleaved packages, story addresses across several documents and OpenXPS story fragments with independently made files, and recover known structure extensions.

## New formats

- **JATS articles**: Read, validate, preserve and convert JATS Archiving and Publishing files, reporting the tag set and version and keeping unknown extensions. Limit creating and editing to the Article Authoring profile at first.
- **HWP and HWPX documents**: Read text, structure, metadata, embedded files and safety findings of Hangul documents, and convert them to DOCX, ODT, HTML, Markdown, PDF and plain text. Keep binary HWP read-only.

## dBASE and FoxPro

- **More DBF variants**: Read files from native dBASE and FoxPro applications, Visual FoxPro `31` and `32` files, and more memo types, field types and code pages. Keep parsing in DbaClientX, as the [DBF reader](../../Sources/OfficeIMO.Reader.Dbf/README.md) describes.
- **Export to DBF**: Export CSV and Excel tables to dBASE III and FoxPro 2 files that open in LibreOffice and a native xBase application. Report shortened field names and reject values that don't fit. The writer belongs in DbaClientX.

## DjVu and CHM

- **DjVu images**: Reconstruct small wavelet images exactly at their short edges, and read more codec versions and JPEG 2000 layers.
- **DjVu on more platforms**: Check DjVu conversion in NativeAOT and browser applications.
- **CHM archives**: Read more multilingual archives from independent compilers and compare their rendered output.
- **CHM exports**: Keep styles with their topic and prevent colliding identifiers in reflowable exports. Add tags and links between topics to PDFs of several topics.

## Old word processor files

- **WordPerfect 5 and 6**: Recover source styles, lists, fields, merged and nested tables, advanced table looks, more character sets, more WPG graphics and box placement.
- **WordStar 3 to 7**: Read more printer, font, color, style and dot commands, linked graphics, and version and code page details. Mark lists guessed from text markers as guesses.
- **Ami Pro**: Read frames, tables, equations, images, fields, notes, headers, footers, sections and page layout, and report unsupported tags.
- **Lotus Word Pro**: Read paragraphs, styles, lists, tables, notes, fields, graphics and layout from the document structure. Today only the text is recovered.
- **Microsoft Works and Write**: Add separate readers for Works 2 to 8 and Write files that recover formatting, styles, lists, fields, notes, tables, images, headers, footers and layout.
- **Word for DOS 4 to 6**: Read styles, lists, tables, annotations, notes, fields, graphics and layout from the formatting tables. Today only the text is recovered.
- **Test files for old word processors**: Collect files from independent sources for every format, including damaged, oversized and active content cases. Check meaning and appearance in DOCX, ODT, HTML, Markdown, PDF and plain text output.

## Old spreadsheet files

- **Excel 2 to 4**: Extend [worksheet recovery](../officeimo.excel-guide.md#recover-excel-24-worksheets) to Macintosh and non-Western files, names and links to other workbooks, shared and array formulas, and more sheet types of BIFF4 workbooks.
- **Lotus 1-2-3**: Recover more formatting, names, database and print settings, charts and links from WK1 and later files, and read more WK3 and WK4 variants with their formulas.
- **Quattro Pro**: Translate WQ1 and WQ2 formulas, extend WB1 beyond cells and internal references, and read WB2, WB3 and QPW files from their structure.
- **Multiplan for DOS**: Read sheets, cells, cached values, safe formulas, names, formatting and comments from the file structure. Today only the text is recovered.
- **Microsoft Works spreadsheets**: Read formatting, comments, print and database details, and safe chart and link records, and open compound and XLR files from their structure.
- **Active content in old spreadsheets**: Find macros, commands, external links, connections, embedded objects and charts from their records in every format. Run and refresh nothing, and keep safe cached values.
- **Test files for old spreadsheets**: Collect files from independent sources for every format, including damaged records, formula limits, code pages and external links. Check results in XLSX, ODS, CSV, HTML and PDF.

## Catalog and integration

- **Support level per format**: State in the capability and conversion catalogs whether each additional format is a full product, read and convert, text recovery or a deliberate boundary. Include versions, safety behavior, preserved content and the origin of test files.
- **Word bibliographies**: Decide on an optional `OfficeIMO.Word.Bibliography` package that maps Word sources to and from [OfficeIMO.Bibliography](../officeimo.bibliography-support-matrix.md). Report losses, and keep Open XML types out of the shared model and `OfficeIMO.Word` free of a new dependency.
