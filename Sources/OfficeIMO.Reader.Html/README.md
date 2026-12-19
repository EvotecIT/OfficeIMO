# OfficeIMO.Reader.Html - HTML reader adapter

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Reader.Html)](https://www.nuget.org/packages/OfficeIMO.Reader.Html)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Reader.Html?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Reader.Html)

`OfficeIMO.Reader.Html` provides a modular HTML, HTM, and XHTML ingestion adapter for `OfficeIMO.Reader.Core`.

## Install

```powershell
dotnet add package OfficeIMO.Reader.Html
```

## Configure

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler()
    .Build();
```

Install `OfficeIMO.Reader.Email` and call `AddMhtmlHandler()` when the input is an MHT/MHTML archive. The dedicated registration reuses this HTML projection without placing MIME dependencies in ordinary HTML or EPUB applications.

For untrusted or size-sensitive HTML:

```csharp
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler(ReaderHtmlOptions.CreateUntrustedHtmlProfile(maxInputCharacters: 100_000))
    .Build();
```

`ReaderHtmlOptions.LoadOptions` exposes the same trust, URL, and complexity policy used by other `OfficeIMO.Html` adapters. `CreateUntrustedHtmlProfile` applies its character cap both before shared parsing and during Markdown projection, so the reader does not maintain a second limit decision.

Stream and file input detects byte-order marks and HTML `meta charset` declarations. Set `ReaderHtmlOptions.Encoding` when the transport or application already knows the encoding:

```csharp
using System.Text;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;

ReaderHtmlOptions htmlOptions = ReaderHtmlOptions.CreatePortableProfile();
htmlOptions.Encoding = Encoding.GetEncoding("iso-8859-1");

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler(htmlOptions)
    .Build();
```

## Examples

### Convert HTML to Markdown chunks

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;

ReaderHtmlOptions htmlOptions = ReaderHtmlOptions.CreatePortableProfile();
htmlOptions.ChunkByHeadings = true;
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler(htmlOptions)
    .Build();

foreach (var chunk in reader.Enumerate("page.html", new ReaderOptions {
    MaxChars = 5_000
})) {
    Console.WriteLine($"{chunk.Id}: {chunk.Location.HeadingPath}");
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
```

### Extract tables from HTML

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler()
    .Build();

IReadOnlyList<ReaderTable> tables = reader.ReadDocument("report.html",
    new ReaderOptions {
        MaxTableRows = 250
    }).ExtractTables();

foreach (var table in tables) {
    Console.WriteLine($"{table.Rows.Count} row(s), {table.ColumnProfiles.Count} column profile(s)");
}
```

### Read the rich document result

```csharp
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddHtmlHandler()
    .Build();
OfficeDocumentReadResult document = reader.ReadDocument("application.html");

foreach (OfficeDocumentFormField field in document.Forms) {
    Console.WriteLine($"{field.Name}: {field.Value}");
}

foreach (OfficeDocumentLink link in document.Links) {
    Console.WriteLine(link.Uri ?? link.DestinationName);
}
```

`reader.ReadDocument("application.html")` dispatches to this native rich mapping.

## What it emits

- HTML converted to Markdown through `OfficeIMO.Markdown.Html`.
- Markdown-shaped `ReaderChunk` output.
- Table extraction with `ReaderTable.ColumnProfiles`.
- Heading-aware chunk metadata when `ReaderHtmlOptions.ChunkByHeadings` is enabled.
- BOM/meta-charset detection with an explicit `ReaderHtmlOptions.Encoding` override.
- HTML-to-Markdown profile, transform, converter, and visual round-trip option pass-through.
- A schema-v5 rich result containing semantic headings, quotes, code, footnotes, list markers, figures, tables, links, form controls, media visuals, metadata, and bounded data-URI image assets.
- ARIA heading levels and accessible link/image names in rich blocks, links, assets, visuals, JSON, and `officeimo.html.*` capability identifiers.

## Boundaries

- Reader adapter configuration belongs here.
- HTML to Markdown conversion belongs in `OfficeIMO.Markdown.Html`.
- Shared extraction contracts belong in `OfficeIMO.Reader.Core`.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`.
- License: MIT.

## Dependency footprint

- **External:** AngleSharp/AngleSharp.Css only through `OfficeIMO.Html`.
- **OfficeIMO:** `OfficeIMO.Reader.Core`, `OfficeIMO.Html`, `OfficeIMO.Markdown`, and `OfficeIMO.Markdown.Html` own parsing, projection, chunks, and rich results. Email, RTF, and MHTML are not part of this package graph.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.
