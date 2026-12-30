# OfficeIMO.Reader.OpenDocument

Native ODT, ODS, ODP, and ODG ingestion, including their flat XML forms FODT, FODS, FODP, and FODG, for `OfficeIMO.Reader.Core`. The adapter uses `OfficeIMO.OpenDocument` and does not invoke LibreOffice or Microsoft Office at runtime.

Configure a reader once, then reuse it:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.OpenDocument;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddOpenDocumentHandler()
    .Build();
IReadOnlyList<ReaderChunk> chunks = reader.Enumerate("report.odt").ToList();
```

The handler emits:

- paragraph-, heading-, and table-aligned ODT chunks;
- bounded sheet/table chunks for ODS, including sheet and A1-range locations;
- slide-aligned ODP chunks with tables and optional speaker notes;
- page-aligned ODG/FODG chunks with shape text, including nested groups in paint order. Drawing warnings identify hidden-layer text inclusion and the bounds of the chunk profile.

Text outside the ordinary blocks follows in chunks of its own: comments, indexes, text boxes, formulas, charts, form fields, footnotes, headers and footers in ODT; comments, shapes, headers and footers in ODS. ODP and ODG chunks hold comments, formulas, charts, connector text and the text of the master page.

ODT cells retain paragraphs, headings, list items, sections and nested tables in document order. Nested cells use tabs and nested rows use line feeds inside the parent cell. The parent table reports truncation at any level. The adapter limits ODT extraction to 32 table levels and 1,000,000 logical cells across tables, including repeated rows, repeated cells and rectangular padding in outer tables. Each level respects `MaxTableRows` and the 256-column cap.

`ReaderOptions.MaxTableRows` bounds table extraction, and `MaxChars` splits oversized paragraph, table, sheet, and slide text using the shared Reader chunker. The Reader normalizes `MaxChars` to at least 256. Split segments preserve source locations and all extracted text; structured table metadata appears on the first segment and remains bounded separately by the row and column limits. Markdown tables may span segments.

Pass `ReaderOpenDocumentOptions` to `AddOpenDocumentHandler(...)` to select `SheetName`, `A1Range`, `HasHeaderRow`, and `IncludeSpeakerNotes`. ODS extraction keeps up to 16,384 columns of a sheet. The number of cells kept from a document grows with its XML and is at least 4,000,000; a sheet beyond it loses columns past the 256th first and then rows, with a warning. More than 100 blank rows in a row are left out with a warning. A formula saved without a result shows as the formula, with a warning. Links in cells are listed up to `MaxLinks`; a repeated cell lists its links once, at its first selected position. Set `ReaderOptions.OpenPassword` to read supported encrypted ODF packages.

`ReaderOpenDocumentOptions.MaxDrawingPages` limits ODG and FODG page extraction after loading the XML. Blank pages count. An over-limit drawing raises `OfficeLimitExceededException` before the first chunk or rich result. The default adds no page limit.

`ReaderOpenDocumentOptions.MaxExtractedCharacters` defaults to 16,000,000 characters plus the size of the document's XML, including every logical occurrence of repeated cells, so only text that a small file repeats can reach it. The limit on link text grows with the size of the XML in the same way. The number of links is limited to 1,000,000 and the number of picture placements to 100,000; picture bytes have no limit of their own beyond the package limits. `ReaderOptions.CreateSafeIngestion()` keeps tight limits for all of them. Extraction rejects inputs exceeding that budget before building joined text and Markdown. Raise it explicitly for trusted larger workloads; `MaxXmlCharacters` separately bounds the parsed XML. Admission and extraction failures throw `OfficeLimitExceededException` with the effective `Limit`. Compression-ratio and encrypted-package failures keep the native cause in `InnerException`. A measured compression ratio is rounded up to a whole number in `Actual`, with the exact value in `Detail`; encrypted failures leave `Limit` and `Actual` null when the package reader does not report them. The failure remains terminal during lazy enumeration, folder, batch and nested ZIP reads. Malformed files keep their ordinary per-file failure behavior.

The platform XML-character ceiling remains a malformed-XML boundary. For a separate native load shared with Reader projection, an ingestion profile can keep XML entry and decrypted-entry byte limits at or below `MaxXmlCharacters`; flat XML additionally requires the input-byte limit at or below that character limit. A document type declaration is skipped and never loaded, and text that uses an entity it declares is refused. Reader's ordinary character policy is not raised automatically.

## Install

```sh
dotnet add package OfficeIMO.Reader.OpenDocument
```

## Text and metadata projection

```csharp
OfficeDocumentReadResult document = reader.ReadDocument("report.odt", new ReaderOptions {
    Projection = ReaderProjection.TextAndMetadata
});
```

This projection emits located native text and metadata while omitting secondary Markdown, image/object assets, visual and form projections. It uses the native deferred binary profile and reports binary entry paths, declared lengths and payload state with `not-requested` coverage. `SupportsTextAndMetadata` in the capability manifest describes this qualified profile. Native input, ZIP expansion and XML limits still apply; Reader output limits are separate.

Encrypted ODF containing non-XML binary entries is refused with the native `UnsupportedProfile` classification before key derivation. Encrypted XML/RDF-only input retains ordinary decryption checks. Flat OpenDocument XML with inline `office:binary-data` is refused before Base64 decoding. The adapter does not fall back to `Full` when this projection is requested. Use the native document's bounded embedded-payload session for explicit selected reads. The default `Full` projection retains rich extraction.

For one native load shared by Reader projection and selected payload reads, call the loaded model extension:

```csharp
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader;
using OfficeIMO.Reader.OpenDocument;

OdtDocument native = OdtDocument.Load("report.odt", new OdfLoadOptions { DeferBinaryPayloads = true });
OfficeDocumentReadResult projected = native.ReadDocument("report.odt", new ReaderOptions {
    Projection = ReaderProjection.TextAndMetadata
});
using var payloads = native.InspectEmbeddedPayloads();
```

The caller retains the native model. This entrypoint applies Reader projection and output budgets without reopening the source; its logical source name is not read or hashed as a file. Input and native loading limits apply at the preceding load, and already expanded payloads cannot be deferred retroactively.

## Rich document inspection

`ReadDocument` also retains native links and bounded image payloads, ODT header/footer/note stories, ODP slide notes and table links, and authored ODP/ODG masters, including unused masters. Source locations distinguish master stories from slide/page content; ODT flow content does not acquire inferred physical pages. Reading external links and image references never fetches their targets. Image placements share already-loaded package payloads by canonical entry path.

Enable `ReaderOptions.Inspection` to collect native revision declarations, sparse ODS formula/cache and annotation prototypes, authored visibility, package feature observations, and bounded safety evidence. Repeated ODS ranges keep original repeat counts and source ranges while the selected A1 range identifies the inspected subset. The result records unsupported form-widget interpretation explicitly because the current owner preserves form XML without a typed widget surface. Source transforms, image OCR, and embedded object execution are not performed.

`ReaderOpenDocumentOptions` bounds rich blocks, link counts/characters, individual image bytes, and total unique image bytes. An exceeded rich resource or native safety ceiling is terminal, with one exception: links in ODS cells beyond `MaxLinks` or `MaxLinkCharacters` are left out, the sheet is still read, and the `ODF_LINKS_TRUNCATED` diagnostic reports it. Table row/column omissions remain explicit in table metadata and diagnostics. The native `HeaderFooters`, master `Shapes`, and their paragraph/table/inline/list editing wrappers persist changes to their owning package part.

## Dependency footprint

- **External:** None; no LibreOffice runtime.
- **OfficeIMO:** `OfficeIMO.Reader.Core` and `OfficeIMO.OpenDocument`; ODT/ODS/ODP/ODG parsing stays in the native package.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.
