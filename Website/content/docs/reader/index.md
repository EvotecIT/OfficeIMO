---
title: Reader and Extraction
description: Deterministic document extraction, rich results, structured records, RAG chunking, and optional OCR with OfficeIMO.Reader.
order: 55
verified: 2026-11-14
---

`OfficeIMO.Reader` is the shared read-only extraction facade for Office and adjacent document formats. It can return simple `ReaderChunk` sequences for indexing, or a rich `OfficeDocumentReadResult` with pages, blocks, tables, links, forms, assets, visuals, OCR candidates, metadata, and structured diagnostics.

Format-specific parsing stays in the owning OfficeIMO package. Optional adapters and OCR providers remain separate packages, so applications install only the formats and runtimes they need.

## Install

Install the adapters used by your application. Each adapter brings the neutral Core contracts. Use `All`
only for a host that deliberately wants every adapter:

```powershell
dotnet add package OfficeIMO.Reader.Word
dotnet add package OfficeIMO.Reader.Pdf
dotnet add package OfficeIMO.Reader.Html
dotnet add package OfficeIMO.Reader.Epub

dotnet add package OfficeIMO.Reader.All
```

`OfficeIMO.Reader.Core` owns contracts, routing, plain text, processing, and custom-handler registration; it has no
format-engine dependencies. Word, Excel, PowerPoint, Markdown, Email, PDF, and the other formats are separate adapters
over their owning OfficeIMO engines.

## Task guides

- [Quick start](/docs/reader/quick-start/): read a document as Markdown or JSON.
- [Chunk documents for search and AI](/docs/reader/chunking/)
- [Read whole folders](/docs/reader/folders/)
- [Extract tables and records](/docs/reader/tables-records/)
- [Check supported formats](/docs/reader/formats/)

## Supported formats

`AddAllOfficeIMOHandlers()` registers the local preset in one isolated builder. The All column shows which handlers the default preset includes. Use a selective builder to register individual handlers such as `AddWordHandler()`, `AddPdfHandler()` or `AddEmailHandlers()`.

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .Build();
```

| Format | Package | Extensions | All |
|---|---|---|:-:|
| Word | Reader.Word | docx, docm, dotx, dotm, doc, dot | ✓ |
| Legacy word processors | Reader.Word | WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Works, Write (wpd, ws, sam, lwp, wps, wri +8 more) | ✓¹ |
| Excel | Reader.Excel | xlsx, xlsm, xlsb, xls, xltx, xlt +5 more | ✓ |
| Legacy spreadsheets | Reader.Excel | Lotus 1-2-3, Quattro Pro, Multiplan, Works, SYLK, DIF (wk1, 123, qpw, wks, slk, dif +13 more) | ✓¹ |
| PowerPoint | Reader.PowerPoint | pptx, pptm, potx, ppsx, ppt, pps +5 more | ✓ |
| PDF | Reader.Pdf | pdf | ✓ |
| OpenDocument | Reader.OpenDocument | odt, ods, odp, odg and flat fodt, fods, fodp, fodg | ✓ |
| Apple iWork | Reader.IWork | pages, numbers, key | ✓ |
| OneNote | Reader.OneNote | one, onetoc2, onepkg | ✓² |
| Project | Reader.Project | mpp, mpt, mpx | ✓³ |
| Access | Reader.Access | mdb, accdb | ✓ |
| Visio | Reader.Visio | vsdx, vsdm, vsd, vdx +8 more | ✓ |
| Publisher | Reader.Publisher | pub | ✓ |
| XPS | Reader.Xps | xps, oxps | ✓ |
| DjVu | Reader.DjVu | djvu, djv | ✓ |
| Email, calendars, contacts | Reader.Email | eml, msg, oft, tnef, mbox, ics, vcf +5 more | ✓ |
| Mailbox stores | Reader.Email | pst, ost, olm, emlx, dbx, nsf, oab | ✓ |
| MHTML | Reader.Email | mht, mhtml | ✓ |
| HTML | Reader.Html | html, htm, xhtml | ✓ |
| EPUB | Reader.Epub | epub | ✓ |
| FictionBook, Mobipocket, comics | Reader.All only | fb2, mobi, azw, azw3, prc, pdb, cbz, cbr, cb7, cbt | ✓ |
| Compiled HTML Help | Reader.Chm | chm | ✓ |
| RTF | Reader.Rtf | rtf | ✓ |
| Markdown | Reader.Markdown | md, markdown, mdown, mkd, mdx | ✓ |
| AsciiDoc | Reader.AsciiDoc | adoc, asciidoc, asc | ✓ |
| LaTeX | Reader.Latex | tex | ✓ |
| DocBook | Reader.DocBook | dbk, docbook | ✓ |
| OPML | Reader.Opml | opml | ✓ |
| Jupyter notebooks | Reader.Jupyter | ipynb | ✓ |
| Subtitles | Reader.Subtitles | srt, vtt | ✓ |
| CSV and TSV | Reader.Csv | csv, tsv | ✓ |
| dBASE / xBase | Reader.Dbf | dbf | ✓ |
| JSON | Reader.Json | json | ✓ |
| XML | Reader.Xml | xml | ✓ |
| TOML | Reader.Toml | toml | ✓ |
| YAML | Reader.Yaml | yaml, yml | ✓ |
| Images | Reader.Image | png, jpg, gif, tiff, webp, svg +7 more | ✓ |
| Archives | Reader.Archives | zip, 7z, rar, cab, tar, gz, zst, xz, br, bz2, iso, deb, rpm and more. Entries go to the other registered handlers, including supported nested entries. | ✓ |
| Plain text | Reader.Core | txt, log; plus a fallback for unknown payloads | ✓ |
| Source code | Reader.Core | cs, ps1, py, js, ts, java, go, rs, c, cpp, sql, sh +62 more; extensionless scripts by their `#!` line | ✓ |
| OCR enrichment | Reader.Ocr | Adds recognized text to other handlers' candidates | |
| HTTP input | Reader.Web | `reader.CreateWebReader(...)` with your `HttpClient` | |

¹ Turn off with `IncludeLegacyWord` or `IncludeLegacySpreadsheet`. ² `Reader.All` leaves sibling-section reads from a `.onetoc2` off. ³ Turn off with `IncludeProject`. The [Reader API reference](/api/reader/) lists every extension each handler claims.
`OfficeIMO.Reader.All` deliberately leaves out OCR engines, process adapters, network clients and hosted providers. Detection still uses content signatures, so a known format with a wrong extension can be routed when the host enables content-first detection.

## Choose the result you need

Use `Enumerate(...)` for indexing-friendly chunks:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler()
    .Build();

foreach (ReaderChunk chunk in reader.Enumerate("proposal.docx")) {
    Console.WriteLine(chunk.Location.HeadingPath ?? chunk.Location.Path);
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
```

Use `ReadDocument(...)` when you need normalized content, source locations and diagnostics.

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .Build();

OfficeDocumentReadResult document = reader.ReadDocument("proposal.docx");

Console.WriteLine($"{document.Pages.Count} pages or source containers");
Console.WriteLine($"{document.Tables.Count} tables");
Console.WriteLine($"{document.Assets.Count} assets");

string json = OfficeDocumentReadResultJson.ToJson(document, indented: true);
```

The document result schema has its own version, which grows when a release adds fields. A library reads the schema versions of earlier releases too. `OfficeDocumentReadResultSchema.CurrentVersion` is the version your installed library writes. `OfficeDocumentReadResultSchema.GetJsonSchema(document.SchemaVersion)` loads the matching schema for the result. The [repository Reader guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.reader.md) describes the source checkout's contract.

Source locations depend on the input and what its adapter could recover. They can identify a page, slide, worksheet range, heading or ZIP member. Check diagnostics and truncation flags before using extracted content as complete source evidence.

## Isolated readers for services

Services and concurrent hosts should freeze their adapters, options, and processors into an isolated reader instance:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Epub;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Pdf;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddPdfHandler()
    .AddHtmlHandler()
    .AddEpubHandler()
    .MaxConcurrentReads(4)
    .Build();

OfficeDocumentReadResult result = await reader.ReadDocumentAsync(
    "handbook.pdf",
    cancellationToken: CancellationToken.None);
```

`Build()` snapshots the configuration. Different reader instances can use different handlers for the same extension without leaking registration state. Async path, stream, byte, and bounded batch APIs preserve input limits, cancellation, deterministic ordering, and caller-owned stream lifetimes.

## Detection and bounds

Reader combines extension, media-type, signature, and structured container evidence. Normal reads preserve known-extension routing; hosts can opt into content-first routing for mislabeled uploads:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .Build();

ReaderDetectionResult detection = reader.Detect("upload.bin");

OfficeDocumentReadResult result = reader.ReadDocument(
    "upload.bin",
    new ReaderOptions {
        DetectionMode = ReaderDetectionMode.PreferContent,
        MaxInputBytes = 100L * 1024 * 1024,
        MaxTableRows = 1_000
    });
```

Detection reports the selected kind, extension/content evidence, confidence, media type, and mismatch state. Input bytes, folder totals, document counts, concurrency, table rows, output characters, and other expansion points have explicit bounds.

## Processing and structured extraction

Register ordered processors when every rich read should receive the same deterministic cleanup or filtering:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler()
    .AddProcessor(new OfficeDocumentBlockNormalizationProcessor())
    .AddProcessor(new OfficeDocumentTableNormalizationProcessor())
    .AddProcessor(new OfficeDocumentLinkNormalizationProcessor())
    .ProcessorFailureBehavior(
        OfficeDocumentProcessorFailureBehavior.ContinueWithDiagnostic)
    .Build();

OfficeDocumentStructuredExtractionResult extracted = reader.ReadDocument("contract.docx").ExtractStructured(
    options: new OfficeDocumentStructuredExtractionOptions {
        MaxRecords = 5_000,
        MaxSections = 500,
        MaxTables = 250
    });
```

The structured extractor emits bounded scalar records, heading sections, named tables, forms, chart and visual summaries, and readiness/security/OCR diagnostics. It is deterministic and does not add an AI client dependency.

## Token-aware RAG chunks

`ReadHierarchical(...)` splits large source chunks by a token budget while preserving document, page/slide/sheet, and heading ancestry:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .Build();

ReaderChunkHierarchyResult hierarchy = reader.ReadHierarchical(
    "policy.docx",
    chunkingOptions: new ReaderHierarchicalChunkingOptions {
        MaxTokens = 800,
        OverlapTokens = 80,
        MaxInputChunks = 10_000,
        MaxOutputChunks = 50_000
    });

foreach (ReaderChunk chunk in hierarchy.Chunks) {
    StoreEmbedding(chunk.Id, chunk.Text, chunk.TokenEstimate ?? 0);
}

// Replace with your vector store.
static void StoreEmbedding(string id, string text, int tokens) { }
```

The result includes deterministic leaf IDs and hashes, exact source spans, overlap/context totals, and a flattened hierarchy sidecar. Supply an `IReaderTokenCounter` when the embedding model requires its exact tokenizer.

## Optional OCR

`OfficeIMO.Ocr` owns the format-neutral `IOcrEngine` request, result, geometry, capability, and diagnostic contracts. `OfficeIMO.Reader.Ocr` executes Reader candidates with bounded count, bytes, concurrency, duration, recognized text, and geometry spans, then merges OCR output as an additional source layer without replacing native text.

- `OfficeIMO.Ocr.Process` bridges a configured executable or service through a versioned JSON protocol.
- `OfficeIMO.Ocr.Tesseract` uses a separately installed Tesseract CLI and exposes TSV line/word geometry.
- Hosts can implement `IOcrEngine` or use `DelegateOcrEngine` for another local or cloud provider.

Neither the Reader OCR integration nor either provider is a transitive dependency of `OfficeIMO.Reader.Core` or `OfficeIMO.Reader.All`. The same engine can be reused with `OfficeIMO.Pdf.Ocr` or a future format integration.

## Package and ownership boundaries

- `OfficeIMO.Reader.Core` owns the shared result, routing, reader limits, diagnostics, processing, structured extraction, and hierarchy contracts. It only carries OCR candidate metadata.
- `OfficeIMO.Ocr` owns recognition contracts; `OfficeIMO.Reader.Ocr` owns optional Reader execution and enrichment.
- Word, Excel, PowerPoint, Markdown, PDF, RTF, HTML, EPUB, Visio, and other format packages own their parsing and inspection models.
- Modular Reader packages adapt those models into the shared result.
- Storage, vector databases, AI clients, and platform-specific services belong in the consuming application or an opt-in provider.

See the [OfficeIMO.Reader.Core package README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.Core/README.md) for the complete API walkthrough and the [Reader API reference](/api/reader/) for generated type documentation.
