---
title: "OfficeIMO.Reader"
description: "Local .NET extraction for Word, Excel, PowerPoint, PDF, email, and more. Get structured results and deterministic chunks for indexing and AI workflows."
layout: product
product_color: "#4f46e5"
install: "dotnet add package OfficeIMO.Reader.All"
nuget: "OfficeIMO.Reader.All"
docs_url: "/docs/reader/"
api_url: "/api/reader/"
preview_id: "reader"
meta.software.name: "OfficeIMO.Reader.All"
meta.software.application_category: "DeveloperApplication"
meta.software.operating_system: "Windows, Linux, macOS"
meta.software.download_url: "https://www.nuget.org/packages/OfficeIMO.Reader.All"
meta.software.price: 0
meta.software.price_currency: "USD"
---

## Why OfficeIMO.Reader?

OfficeIMO.Reader extracts documents in process without an Office installation or a service. Read Word, Excel, PowerPoint, PDF, email, Markdown, and other formats through one API. Use structured blocks and tables for inspection or deterministic chunks with available source locations, optional source hashes, and token estimates for search and AI ingestion. Add an OCR provider when you need text from images or scans.

## Features

- **Extract from Word, Excel, PowerPoint, Markdown & PDF** — one result model across the supported handlers you install
- **Modern and legacy Office input** — route formats such as `.doc`, `.xls` and `.ppt` through their OfficeIMO engines. Extraction and password support depend on the format and profile.
- **Deterministic extraction chunks** — emit stable chunk boundaries with configurable character and row limits
- **Source locations** — cite available pages, slides, sheet ranges, headings and container members
- **Token estimates per chunk** — budget prompts and indexing payloads without an extra preprocessing pass
- **Folder batch processing** — process entire directories with progress callbacks, skip reporting, and cancellation support
- **Pluggable handler registration** — register custom extractors for proprietary or domain-specific formats
- **Adapter packages** — add CSV, JSON, XML, HTML, EPUB, ZIP, or structured text support without bloating every reader deployment

## What teams build with Reader

| Workflow | Output | Why Reader fits |
|----------|--------|-----------------|
| Knowledge ingestion services | Chunked text plus source IDs and token estimates for vector stores and semantic search | One extractor handles mixed Office and adjacent formats with the same result model |
| Compliance and review pipelines | Searchable evidence bundles with headings and citations | Stable chunk boundaries make reviews and re-runs easier to compare |
| File-share indexing jobs | Normalized documents ready for Lucene, Elasticsearch, or Azure AI Search | Batch extraction works well in workers, scheduled jobs, and containers |
| Content migration tools | Markdown, JSON, or sidecar artifacts derived from legacy documents | Structured extraction keeps enough source context to transform before re-emitting |

## Reader package family

| Package | Use it when |
|---------|-------------|
| `OfficeIMO.Reader.Core` | You need neutral contracts, plain text, or custom handler registration without a format engine. |
| `OfficeIMO.Reader.Word` / `.Excel` / `.PowerPoint` / `.Markdown` / `.Pdf` / `.Email` | You need only the named format and its owning engine. |
| `OfficeIMO.Reader.All` | One application needs a preset of local format adapters. |
| `OfficeIMO.Reader.Csv` | CSV and TSV files should flow through the same chunking and metadata model. |
| `OfficeIMO.Reader.Json` | JSON payloads need deterministic document slices for indexing or review. |
| `OfficeIMO.Reader.Xml` | XML documents should keep element-aware source context during extraction. |
| `OfficeIMO.Reader.Html` | HTML input should be normalized through the Markdown/Reader pipeline. |
| `OfficeIMO.Reader.Epub` | EPUB books or packaged publications belong in the same ingestion workflow. |
| `OfficeIMO.Reader.Archives` | Documents inside ZIP, 7z, RAR, CAB, TAR and compressed files should go to the handlers you registered. |

## Quick start

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler()
    .Build();

var chunks = reader.Enumerate("report.docx", new ReaderOptions {
    MaxChars = 4_000,
    ComputeHashes = true
}).ToList();

foreach (var chunk in chunks)
{
    Console.WriteLine($"{chunk.Id} :: {chunk.Kind} :: ~{chunk.TokenEstimate ?? 0} tokens");
    Console.WriteLine(chunk.Location.HeadingPath ?? chunk.Location.Path ?? "unknown");
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
    Console.WriteLine();
}

var documents = reader.EnumerateFolderDocuments(
    folderPath: "./documents",
    folderOptions: new ReaderFolderOptions
    {
        Recurse = true,
        DeterministicOrder = true,
        MaxFiles = 500
    },
    options: new ReaderOptions
    {
        MaxChars = 4_000,
        ComputeHashes = true
    },
    onProgress: progress =>
        Console.WriteLine($"{progress.Kind}: scanned={progress.FilesScanned}, parsed={progress.FilesParsed}, skipped={progress.FilesSkipped}, chunks={progress.ChunksProduced}")
).ToList();

Console.WriteLine($"Processed {documents.Count} files");
Console.WriteLine($"Parsed {documents.Count(d => d.Parsed)} files");
Console.WriteLine($"Returned {documents.Sum(d => d.ChunksProduced)} chunks");
```

## Typical ingestion flow

1. Detect the source format and extract chunks, headings, tables, visuals, and source information with one API call.
2. Normalize the result into a shape your pipeline understands, regardless of whether the input was Word, Excel, PowerPoint, Markdown, PDF, or text.
3. Tune `ReaderOptions` so citations and downstream embeddings stay stable across repeated runs.
4. Store the chunks, source hashes, and source references in your vector store, search index, or audit trail.
5. Reuse the same extractor in local tools, hosted services, or CI jobs without changing the document pipeline.

## Compatibility

| Target Framework  | Supported |
|-------------------|-----------|
| .NET 10.0         | Yes       |
| .NET 8.0          | Yes       |
| .NET Standard 2.0 | Yes       |
| .NET Framework 4.7.2 | Yes   |

OfficeIMO.Reader targets the same cross-platform .NET runtimes as the packages it builds on, and the core extraction flow is a good fit for containers, hosted services, and server-side indexing jobs. As with any mixed-format pipeline, validate your exact deployment shape, input set, and runtime targets before treating it as broadly portable across every environment.

## Related guides

| Guide | Description |
|-------|-------------|
| [Reader documentation](/docs/reader/) | Learn the core extraction model, chunking workflow, adapter family, and ingestion patterns. |
| [Reader API reference](/api/reader/) | Browse `OfficeDocumentReader`, `ReaderOptions`, chunk models, and handler extension points. |
| [AOT and trimming](/docs/advanced/aot-trimming/) | Review runtime and deployment guidance for lean extraction services. |
| [Reader tutorial](/blog/reading-documents-with-reader/) | Walk through chunk inspection, folder ingestion, and indexing-oriented extraction patterns. |
| [OfficeIMO.Markdown](/products/markdown/) | Pair extraction with markdown rendering and transformation workflows. |
| [Downloads](/downloads/) | Pick the core reader package or one of the specialized adapter packages. |
