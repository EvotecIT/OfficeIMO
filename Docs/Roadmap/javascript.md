# JavaScript

The `@evotecit/officeimo` package writes Excel, CSV and PDF files in browsers and Node.js. The [package README](../../Sources/OfficeIMO.JavaScript/README.md) lists what it supports, and the [architecture page](../officeimo.javascript-architecture.md) describes its layers. OfficeIMO-owned shaping is under [text shaping](text-shaping.md).

## Portable browser exports

- **Milestone 4 standard export in CanopyX and HtmlForgeX**: Make [OfficeIMO.JavaScript.Assets](../../Sources/OfficeIMO.JavaScript.Assets/README.md) their standard Excel and PDF export of the current view, keeping filter, sort, column order, visibility, typed data and licensed fonts. Keep native XLSX and pdfmake customization behind an explicit choice of the older engine.
- **Exports in SharePoint**: Check inline and bundled export scripts in SharePoint reports shown through UltimateHtmlViewer.
- **One CSV writer**: Decide whether CanopyX and HtmlForgeX keep their own browser CSV code or use the OfficeIMO writer.

## Word, Excel and PowerPoint files

- **Milestone 6 richer workbook import**: Extend [CSV and XLSX import](../../Sources/OfficeIMO.JavaScript/README.md#import-csv-and-xlsx) to formulas, richer styles or template content when an application needs them. Support and check each one separately.
- **Milestone 7 Word export**: Add a Word writer for browsers with paragraphs, headings, lists, tables, images, headers, footers and sections, using the same terms as `OfficeIMO.Word`. Check the files with independent DOCX readers.
- **Milestone 8 PowerPoint export**: Add a PowerPoint writer for browsers with text, tables, images and charts as visuals. Check the files with independent PPTX readers.

## PDF text

- **More scripts in PDF text**: Extend the [optional typography support](../../Sources/OfficeIMO.JavaScript/README.md#optional-multilingual-pdf-shaping) beyond Latin and Arabic from Unicode 13, with explicit font fallback and shaped decorations and drawing text. Check shaping, appearance and extracted text for each script, and keep rejecting unsupported text.
- **Selecting and copying mixed-direction text**: Check selection, search and copy order in named desktop PDF readers for wrapped reports that mix left-to-right and right-to-left text.
- **Shaped text in offline reports**: Support shaped PDF text in self-contained HTML reports, with fonts and WebAssembly supplied by the host under its content security policy. Require no server, never skip shaping silently, and keep the existing local-file export working.

## PDF accessibility

- **Tagged reports in assistive technology**: Check [tagged PDF reports](../../Sources/OfficeIMO.JavaScript/README.md#tagged-pdf-reports) with named readers and screen readers for spanning headings, footers, grouped reports, header associations, navigation and speech. Claim accessible PDF or PDF/UA conformance only with that evidence.
- **Wide tables in macOS Preview**: Make a table split across page bands read as one table with whole repeated headings, or report why it doesn't. Preview shows separate tables per page and fragmented headings today.
