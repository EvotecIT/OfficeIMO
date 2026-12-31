# OfficeIMO.Reader.DocumentExtraction

`OfficeIMO.Reader.DocumentExtraction` plugs the OfficeIMO reader into Microsoft's preview
[`Microsoft.Extensions.DocumentExtraction`](https://devblogs.microsoft.com/dotnet/document-extraction-dotnet-preview/)
abstraction. Word, Excel, PowerPoint, PDF, HTML, EPUB, email, OpenDocument and the other formats OfficeIMO reads are
extracted in process, with no Office installation, service or model call, into the shared `ExtractionDocument` model.

The Microsoft packages are previews and their APIs are marked experimental (`EXTEXP0019`, `MEDE0001`), so code that
uses `ExtractionDocument` needs to suppress those diagnostics. This package targets `net10.0`.

## Install

This package isn't on NuGet yet. It will be published once `Microsoft.Extensions.DocumentExtraction` has a stable
release, because a stable package can't depend on a preview one. Until then, reference the project from this repository
alongside the reader packages:

```powershell
dotnet add reference path/to/OfficeIMO/Sources/OfficeIMO.Reader.DocumentExtraction/OfficeIMO.Reader.DocumentExtraction.csproj
dotnet add package OfficeIMO.Reader.All
```

`OfficeIMO.Reader.All` registers every OfficeIMO format. To keep the dependency graph small, reference only the
`OfficeIMO.Reader.{Format}` packages you need and register those handlers instead.

## Extract a document

```csharp
using Microsoft.Extensions.Documents;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.DocumentExtraction;

using var client = new OfficeIMODocumentExtractionClient(builder => builder.AddAllOfficeIMOHandlers());

await using FileStream stream = File.OpenRead("policy.docx");
ExtractionDocument document = await client.ExtractAsync(
    stream,
    "policy.docx",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document");

foreach (ExtractionDocumentElement element in document.EnumerateContent()) {
    // Text, table and image elements in document order.
}
```

The media type selects the format when the identifier has no matching extension, so uploads named `upload-42` work.
When you don't know the media type, pass `application/octet-stream`: it means "detect it", and the client falls back
to the identifier's extension and content detection. It also passes through middleware such as `UseLogging()`, which
rejects an empty media type. The client never disposes the stream.

```csharp
ExtractionDocument document = await client.ExtractAsync(stream, "upload-42", "application/octet-stream");
```

If you already have an `OfficeDocumentReadResult`, `result.ToExtractionDocument("id")` does the same mapping without
reading again.

## Register with dependency injection

```csharp
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DocumentExtraction;
using OfficeIMO.Reader.All;

builder.Services
    .AddOfficeIMODocumentExtraction(reader => reader.AddAllOfficeIMOHandlers())
    .UseLogging();

// Next to other providers, under a key:
builder.Services.AddKeyedOfficeIMODocumentExtraction("office", reader => reader.AddAllOfficeIMOHandlers());
```

Both return the abstraction's `DocumentExtractionClientBuilder`, so `DelegatingDocumentExtractionClient` middleware and
`UseLogging()` compose as with any other provider. Without a reader callback, an `OfficeDocumentReader` registered in
the container is used. `GetService(typeof(OfficeDocumentReader))` returns the reader behind the client.

## What the document contains

| OfficeIMO data | `ExtractionDocument` |
| --- | --- |
| Headings | Nested `ExtractionDocumentSection`s; the heading is the first element, with role `heading` and `HeadingLevel` |
| Content before the first heading | A root section without a heading |
| Paragraphs | `ExtractionDocumentTextElement` without a role |
| Lists | A section per list, with a child section for each deeper level; items have role `listItem` and the marker in their text (`1. First step`). Adjacent lists stay separate sections when the reader identifies them (`OfficeDocumentBlock.ListId`: HTML, EPUB, CHM, RTF, PowerPoint, Publisher, iWork) |
| Hyperlinks | An `AIAnnotation` on the text with a `TextSpanAnnotatedRegion` over the link text, and `kind` = `link` and `uri` in its `AdditionalProperties` |
| Other block kinds | A well-known role (below), otherwise the OfficeIMO kind, for example `speaker-notes` or `comment` |
| Tables | `ExtractionDocumentTableElement`; a source header row becomes cells with role `columnHeader` |
| Images | `ExtractionDocumentImageElement` with the bytes as `DataContent`, alternative text, and OCR text when an OCR processor ran |
| Pages, slides, sheets | `SourcePages` (`page-N`, `slide-N`, `sheet-Name`), referenced from each element's `Sources` |
| PDF geometry | Page dimensions in points with a bottom-left origin, and polygons for regions with an area |
| Title, author, subject, keywords and format metadata | `ExtractionDocument.Metadata` |
| The full OfficeIMO result | `ExtractionDocument.RawRepresentation`; each payload's `RawRepresentation` holds its block, table or asset |

Block kinds map to the well-known camelCase roles of the shared model:

| Role | OfficeIMO block kinds |
| --- | --- |
| `title` | `title` |
| `heading` | `heading` |
| `caption` | `caption` |
| `footnote` | `footnote`, `endnote` |
| `listItem` | `list-item` |
| `code` | `code`, `code-block` |
| `formula` | `formula`, `equation`, `math` |
| `quote` | `quote`, `blockquote` |
| `pageHeader`, `pageFooter`, `pageNumber` | `header`, `footer`, `page-number` and their `page-` forms |
| `columnHeader` | Table header cells |

The original kind stays in `officeimo.blockKind`. Row header cells (`rowHeader`) are not reported, because the
OfficeIMO table model does not record them yet.

Data the shared model has no slot for goes into `AIContent.AdditionalProperties` on the element payload, or into
`ExtractionDocument.Metadata` for document-wide lists. The keys are constants on `OfficeIMOExtractionPropertyNames`:

| Key | Where | Value |
| --- | --- | --- |
| `officeimo.blockKind`, `officeimo.blockId`, `officeimo.blockAnchor` | Text payloads | OfficeIMO block kind, identifier and source anchor |
| `officeimo.headingPath` | Any payload | Heading path, such as `Intro > Scope` |
| `officeimo.sourcePath` | Located payloads and nested sections | Reader source path, including the virtual member path for an archive or attachment |
| `officeimo.memberMetadata` | Nested sections | Document metadata, links, forms and diagnostics scoped to that member |
| `officeimo.listLevel`, `officeimo.listMarker`, `officeimo.listIndex` | List items | Nesting depth as the reader reports it, displayed marker, ordered index |
| `officeimo.destinationName`, `officeimo.destinationPage` | Link annotations | Target of a link inside the document |
| `officeimo.sheet`, `officeimo.a1Range` | Spreadsheet content | Worksheet name and cell range |
| `officeimo.slide` | Presentation content | Slide number |
| `officeimo.tableTitle`, `officeimo.tableKind`, `officeimo.tableTruncated`, `officeimo.tableTotalRowCount` | Table payloads | Table details and truncation |
| `officeimo.assetId`, `officeimo.assetTitle`, `officeimo.assetFileName`, `officeimo.imageWidth`, `officeimo.imageHeight` | Image payloads | Asset details |
| `officeimo.ocrProvider`, `officeimo.ocrConfidence` | Image payloads | OCR provenance |
| `officeimo.links` | Document metadata | Every link the reader reported, including those without a text element to attach to (PDF link areas, spreadsheet cell links) |
| `officeimo.formFields`, `officeimo.diagnostics` | Document metadata | Lists of string-keyed dictionaries |
| `officeimo.inputKind`, `officeimo.sourceHash` | Document metadata | Detected format and SHA-256 of the source |

Nested documents are mapped into their own sections without repeating their flattened parent chunks. Page, slide, and
sheet frame identifiers are scoped to each member, so two attachments can each retain their own page 1.

## Options

`OfficeIMODocumentExtractionOptions` sets client defaults: `ReaderOptions` (limits, passwords, hashing),
`IncludeAssetPayloads` and `IncludeRegions`. Per call, pass reader options through
`DocumentExtractionOptions.AdditionalProperties["officeimo.readerOptions"]`. `ExtractorName` and any other additional
property are rejected with `NotSupportedException`, as the abstraction requires for unsupported settings.

## Limits

- A merged cell carries its row and column span, and the positions it covers are `null`. Formats whose reader reports no
  `ReaderTable.MergedCells`, and header cells of tables with several header rows, keep 1×1 cells.
- Readers name columns `Column 1`, `Column 2`... when the source has no header row; those tables get no header cells.
  Headers that really have such names are kept: `ReaderTable.GeneratedColumns` tells them apart.
- PDF text lines are reported as baselines, so text elements reference their page without a polygon. Tables and images
  carry polygons.
- Word images have no position in the read result, so they are placed in a trailing section.
- Links are attached to text for formats whose reader ties a link to its paragraph (Word, PowerPoint, OpenDocument,
  HTML). PDF links and spreadsheet cell links appear in `officeimo.links` only. Readers report a link's text but
  not its position, so a link whose text also appears unlinked in the same paragraph is left in `officeimo.links`
  rather than attached to the wrong words.

## Targets and dependencies

- Target: `net10.0`.
- OfficeIMO dependencies: `OfficeIMO.Reader.Core`.
- External dependencies: the preview packages `Microsoft.Extensions.DocumentExtraction` and `Microsoft.Extensions.DocumentExtraction.Abstractions`, which bring in `Microsoft.Extensions.AI.Abstractions`.
- License: MIT.
