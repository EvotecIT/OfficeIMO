# OfficeIMO.Chm.Markdown

Recover a compiled help book as linked Markdown through `OfficeIMO.Chm` and the canonical `OfficeIMO.Markdown.Html` converter.

## Install

```sh
dotnet add package OfficeIMO.Chm.Markdown
```

```csharp
using OfficeIMO.Chm;

ChmDocument book = ChmDocument.Load("manual.chm");
OfficeConversionReport report = book.SaveAsMarkdown("manual.md");
foreach (var diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

Use `ToMarkdown(options, out report)` for an editable `MarkdownDocument` from the canonical Markdown engine. `ChmMarkdownExportOptions.ConversionOptions` selects topic paths and bounds aggregate HTML and images; `MarkdownOptions` takes `HtmlMarkdownExportOptions` to choose the existing Markdown conversion/write policy. `ToMarkdown()` is a convenience wrapper; use the result API to retain fidelity evidence or set `LossPolicy = OfficeLossPolicy.Fail` for strict acceptance. `FileConflict` and `MaxOutputBytes` apply to saves.

Topic headings and links receive unique book anchors. Archive images are embedded as data URLs by default. Contents order is retained; compiled keyword-index and help-viewer features remain exposed by the source CHM model. Layout, styles and unsupported HTML structures follow the Markdown engine's reported conversion boundaries. See [CHM support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Chm/SUPPORT.md).

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Chm.Markdown` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
