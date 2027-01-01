# OfficeIMO.Reader.Xml - XML reader adapter

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Reader.Xml)](https://www.nuget.org/packages/OfficeIMO.Reader.Xml)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Reader.Xml?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Reader.Xml)

`OfficeIMO.Reader.Xml` provides a modular XML ingestion adapter for `OfficeIMO.Reader.Core`.

## Install

```powershell
dotnet add package OfficeIMO.Reader.Xml
```

## Configure

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Xml;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddXmlHandler()
    .Build();
```

## Examples

### Convert XML elements and attributes into chunks

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Xml;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddXmlHandler(new ReaderXmlOptions {
        ChunkRows = 150,
        MaxDepth = 128,
        MaxNodes = 200_000,
        MaxScalarLength = 1_048_576,
        IncludeMarkdown = true
    })
    .Build();

foreach (var chunk in reader.Enumerate("configuration.xml")) {
    Console.WriteLine($"{chunk.Id}: {chunk.Location.Path}");
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
```

### Read XML from a bounded stream

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Xml;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddXmlHandler()
    .Build();

await using var stream = File.OpenRead("upload.xml");
var chunks = reader.Enumerate(stream, "upload.xml", new ReaderOptions {
    MaxInputBytes = 10L * 1024L * 1024L,
    MaxChars = 4_000
}).ToList();
```

## What it emits

- XML tree traversal to element/attribute path rows. Text after a child element gets its own `text()` row there, so mixed
  content keeps its reading order.
- Chunked structured output with optional Markdown tables.
- Path and stream dispatch.
- Warning chunks for malformed XML.
- Complete scalar values within the configured parser limits.

The pull parser checks nesting, node count, and scalar length before building chunk output.
The defaults accept 128 element levels, 200,000 XML nodes and attributes, and 1,048,576
characters per attribute or run of element text. Input over a parser limit is returned as its source
text behind a warning that names the limit; a value is never shortened.
Raise `ReaderXmlOptions` limits explicitly for trusted larger inputs. `ReaderOptions.MaxInputBytes`
and aggregate `ResourceLimits` still apply independently.

## Boundaries

- Reader adapter configuration belongs here.
- Shared extraction contracts belong in `OfficeIMO.Reader.Core`.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`.
- License: MIT.

## Dependency footprint

- **External:** None beyond platform XML APIs.
- **OfficeIMO:** `OfficeIMO.Reader.Core` owns traversal projection, chunking, limits, locations, and warnings.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.
