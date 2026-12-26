# OfficeIMO.OneNote.Pdf

`OfficeIMO.OneNote.Pdf` converts the typed offline OneNote model to PDF without Microsoft Graph, a OneNote installation, or a commercial dependency. It provides a semantic document path and a position-preserving page path.

## Install

```sh
dotnet add package OfficeIMO.OneNote.Pdf
```

## Semantic PDF

The semantic path projects OneNote through `OfficeIMO.OneNote.Markdown`, then uses the first-party `OfficeIMO.Markdown.Pdf` and `OfficeIMO.Pdf` engines. It favors selectable text and normal document reflow:

```csharp
using OfficeIMO;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;

OneNoteSection section = OneNoteSection.Load("Section.one");
OfficeConversionReport report = section.SaveAsPdf("Section.pdf");
using PdfDocument pdf = section.ToPdf();
```

`SaveAsPdf` and `SaveAsPdfAsync` write to a path or a stream; `ToPdf` returns the document, and its `ToBytes()` gives the bytes.

OneNote pages are free-form canvases. The current `SemanticDocument` mode intentionally flattens them into reading order. The conversion report covers canvas flattening, formatting simplification, unresolved asset placeholders, link-only binary assets, opaque omissions, and source diagnostics. It does not claim pixel parity with the OneNote desktop canvas.

Pictures and ink drawings are embedded by default, and To Do tags appear as ☐/☑ with other tags as their symbol. Use `OneNotePdfExportOptions.ProjectionOptions` for conflict/version inclusion and asset destinations, and `OneNotePdfExportOptions.MarkdownOptions` for the intermediate Markdown-to-PDF layout, fonts, image policy, and diagnostics.

OneNote PDF export adds multilingual fallback candidates in addition to the normal document, monospace, and symbol candidates. The balanced default uses installed fonts while denying arbitrary local and remote reads; portable deterministic mode is explicit. Conversion clones both projection and PDF options so reusable caller configuration is not mutated:

```csharp
using OfficeIMO;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;

var options = new OneNotePdfExportOptions {
    MarkdownOptions = new MarkdownPdfExportOptions {
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost() }
    }
};

OfficeConversionReport report = null!;
options.OnReport = r => report = r;
using PdfDocument pdf = section.ToPdf(options);
foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
pdf.Save("Section.pdf");
```

Invalid Unicode noncharacters and native control codes are normalized by `OfficeIMO.OneNote.Markdown` before layout. Valid characters that remain uncovered by the configured fonts still produce the normal PDF conversion diagnostic rather than being silently discarded.

## Visual page PDF

The visual path uses the same positioned `OfficeDrawing` canvas as PNG/JPEG/TIFF/SVG/WebP and visual HTML export. Each page is written edge-to-edge at the canvas's page geometry as vector content: text stays real PDF text that can be searched, selected, and extracted, with the installed fonts it names embedded as subsets and Unicode fallbacks added when the text needs them. Freeform placement, tables, ink, structured math, and attachment placeholders are drawn as vectors, and embedded pictures keep their own bytes and alternative text. PDF settings such as metadata and encryption are in the same place as for the semantic document, `MarkdownOptions.PdfOptions`; running headers and footers are left out of visual pages.

```csharp
var visualOptions = new OneNotePdfExportOptions {
    Mode = OneNoteProjectionMode.VisualPages,
    PageRendering = new OneNoteImageExportOptions {
        // Optional: decoder for additional embedded source image formats.
        ImageCodec = applicationImageCodec
    },
    MarkdownOptions = { PdfOptions = { Properties = { Title = "Project notebook" } } }
};

OfficeConversionReport visual = section.SaveAsPdf("Section-visual.pdf", visualOptions);
foreach (var warning in visual.Diagnostics) {
    Console.WriteLine($"{warning.Code}: {warning.Message}");
}
```

JPEG and PNG pictures are embedded as they are, and other formats the PDF writer decodes itself are normalized by it. A picture in any other format is decoded by `PageRendering.ImageCodec` and embedded as PNG for that picture only, reported as `ONENOTE_PDF_IMAGE_RASTERIZED`; when nothing can decode it, a visible placeholder is drawn and `image-source-decode-fallback` is reported. The rest of the page stays vector.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.OneNote.Markdown`, `OfficeIMO.Markdown.Pdf` and `OfficeIMO.Core`.
- External dependencies: none beyond those packages.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.OneNote.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
