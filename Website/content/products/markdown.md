---
title: "OfficeIMO.Markdown"
description: "Build, parse, and render Markdown with a typed AST and fluent API. Multiple reader profiles, HTML rendering, and zero dependencies."
layout: product
meta.showcase_id: "release-readiness-report"
product_color: "#7c3aed"
install: "dotnet add package OfficeIMO.Markdown"
nuget: "OfficeIMO.Markdown"
docs_url: "/docs/markdown/"
api_url: "/api/markdown/"
meta.software.name: "OfficeIMO.Markdown"
meta.software.application_category: "DeveloperApplication"
meta.software.operating_system: "Windows, Linux, macOS"
meta.software.download_url: "https://www.nuget.org/packages/OfficeIMO.Markdown"
meta.software.price: 0
meta.software.price_currency: "USD"
---

## Why OfficeIMO.Markdown?

OfficeIMO.Markdown is a purpose-built Markdown engine for .NET. It gives you a strongly typed AST, a fluent builder for document construction, and multiple reader profiles so you can parse CommonMark, GFM, or OfficeIMO-flavored Markdown with one library. Every node carries source span information, which makes it a practical fit for tooling, linters, and editor integrations.

## Features

- **Fluent document builder** — construct Markdown documents programmatically with a chainable API
- **Typed block & inline AST model** — headings, paragraphs, lists, tables, code blocks, emphasis, links, and images as strongly typed objects
- **Source spans for every node** — line, column, and offset tracking for diagnostics and editor support
- **Multiple reader profiles** — OfficeIMO, CommonMark, GFM, and Portable profiles with configurable strictness; CommonMark 0.31.2: 652/652 spec examples
- **HTML rendering** — emit fragment or full-page HTML with customizable templates
- **Front matter support** — read, edit and write YAML front matter, including nested values, through OfficeIMO.Yaml without losing comments or formatting
- **TOC helpers & callouts** — generate table of contents from headings and render note/warning/tip callouts
- **Tables from objects** — build Markdown tables directly from collections with column selectors
- **Input normalization presets** — normalize line endings, whitespace, and encoding before parsing
- **Post-parse document transforms** — rewrite, filter, or augment the AST after parsing
- **Extension API** — register custom block and inline parsers for domain-specific syntax
- **Zero external dependencies** — ships as a single assembly with no third-party references

## Quick start

```csharp
using OfficeIMO.Markdown;

var doc = MarkdownDocument.Create()
    .FrontMatter(new { title = "Release Notes", tags = new[] { "docs", "release" } })
    .H1("Release Notes")
    .Paragraph("Version 3.0 introduces several improvements.")
    .H2("New Features")
    .BulletList(ul => ul
        .Item("Fluent document builder")
        .Item("Typed AST and traversal helpers")
        .Item("HTML fragment and full-page rendering"))
    .H2("Performance")
    .Table(t => t
        .Headers("Package", "Change", "Owner")
        .Row("OfficeIMO.Markdown", "Typed AST traversal", "Documentation")
        .Row("OfficeIMO.Word.Markdown", "Word conversion", "Automation")
        .Row("OfficeIMO.Markdown.Html", "HTML conversion", "Web"))
    .Code("powershell", "dotnet add package OfficeIMO.Markdown");

string markdown = doc.ToMarkdown();
string html = doc.ToHtml(new MarkdownHtmlExportOptions { Kind = MarkdownHtmlKind.Fragment });

var parsed = MarkdownDocument.Parse(
    markdown,
    MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());

// Inspect the AST
foreach (var block in parsed.DescendantsAndSelf())
{
    Console.WriteLine(block.GetType().Name);
}
```

## Compatibility

| Target Framework  | Supported |
|-------------------|-----------|
| .NET 10.0         | Yes       |
| .NET 8.0          | Yes       |
| .NET Standard 2.0 | Yes       |
| .NET Framework 4.7.2 | Yes   |

The CommonMark profile matches all 652 examples of the official CommonMark 0.31.2 specification, and the GFM profile passes all 52 tracked cmark-gfm extension fixtures. The [compatibility matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.markdown.compatibility-matrix.md) lists every extension family and its exact boundary.

OfficeIMO.Markdown runs on Windows, Linux, and macOS. Its checked-in NativeAOT smoke publishes and executes fluent composition and rendering; use the deployment guide to reproduce that baseline and then add the exact extensions your application needs.

## Related guides

| Guide | Description |
|-------|-------------|
| [Markdown documentation](/docs/markdown/) | Start with the package overview and document model. |
| [Builder API](/docs/markdown/builder/) | Compose documents fluently with headings, tables, and callouts. |
| [PSWriteOffice Markdown cmdlets](/docs/pswriteoffice/open-text-formats/#markdown) | Generate Markdown from PowerShell objects and scripts. |
| [Word to Markdown](/docs/converters/word-markdown/) | Convert between Word documents and Markdown workflows. |
