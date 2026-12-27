# OfficeIMO.Visio.Pdf

`OfficeIMO.Visio.Pdf` converts Visio documents to searchable PDFs. By default
each Visio page becomes a physical PDF page drawn as vector artwork; a semantic
text and topology report is available instead. `OfficeIMO.Visio` owns source
projection, and `OfficeIMO.Pdf` owns PDF composition. Reader packages are not
part of this conversion boundary.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Pdf;

VisioDocument diagram = VisioDocument.Load("architecture.vsdx");
OfficeConversionReport report = diagram.SaveAsPdf("architecture.pdf");

using PdfDocument pdf = diagram.ToPdf();
byte[] bytes = pdf.ToBytes();
```

`ToPdf`, `ToPdfAsync`, `SaveAsPdf` and `SaveAsPdfAsync` follow the shared
conversion contract: saving returns `OfficeConversionReport`, `ToPdf` returns the
model and passes its report to `OnReport`, and `ToPdfAsync` returns both
as `OfficeConversionResult<PdfDocument>`. The async forms run the CPU-bound
conversion on the thread pool and write the output asynchronously.

## Install

```sh
dotnet add package OfficeIMO.Visio.Pdf
```

## Diagram pages

The default `DiagramPages` mode projects the cached artwork into shared Drawing scenes and
creates one PDF page for each source page, in source order. Page dimensions
include the drawing scale; PDF margins are zero. Blank and background pages
remain separate pages. Each page also paints its associated background chain,
deepest background first, with each background's own physical scale and layer
policy. Composition uses the physical lower-left origin without resizing a
background to the foreground page.
Artwork crossing a page edge keeps its original placement; the PDF page bounds
clip the visible result.

```csharp
using OfficeIMO;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Pdf;

VisioDocument diagram = VisioDocument.Load("architecture.vdx");
var drawingOptions = new VisioDrawingOptions {
    LayerMode = VisioLayerRenderMode.Printable
};
// Supply licensed font bytes under the source family name when needed.
drawingOptions.Fonts.Add("Arial", File.ReadAllBytes("fonts/Arial.ttf"));
OfficeConversionReport report = diagram.SaveAsPdf("architecture.pdf", new VisioPdfExportOptions {
    DrawingOptions = drawingOptions
});
foreach (var diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Location}: {diagnostic.Code}: {diagnostic.Message}");
```

The [cached page projection](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.visio-guide.md#diagram-page-scenes)
retains supported outlines with exact arc, ellipse and Bezier curves, cached
linear, radial and rectangular gradient fills, shadows, physical strokes, distinct arrowhead kinds,
text runs and paragraphs, connector routes and bitmap placements. Shape and
connector hyperlinks become PDF link annotations; a link to another page jumps
to that page. The selected layer policy filters both
painted and searchable page content, including associated backgrounds.
Missing or cyclic background references remain preserved in the source and
report omissions. Native rendering acceptance for background chains with
different page sizes or scales remains open. ShapeSheet recalculation, theme effects other
than shadows, data graphics recalculated from edited shape data, connector fill artwork and exact arrow appearance remain outside the qualified profile. Cached shape reflections
follow the [native placement contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.visio-guide.md#cached-shape-text-frame-placement); native reflected-text appearance acceptance remains open. Text keeps its size and overflows a frame that is too small, as in Visio. Spline and NURBS
flattening and arrow proportions report approximations; content that still cannot fit a frame and
unprojected content report omissions.

`DrawingOptions` supplies the same font faces and shaping provider to the scenes
and PDF font resolver. `PdfCreateOptions` configures PDF metadata, security, font
resources and generation policy. Explicit PDF font families take precedence
when overlaid with drawing fonts. Both options are copied for the operation.
Text-clipping diagnostics use the effective PDF font and shaping resources,
including those overrides.
`VisioOptions` and `ProjectionOptions` belong to `SemanticReport` and
`DrawingOptions` to `DiagramPages`; the other mode does not read them. PDF writer
settings always come from `PdfOptions`, so `ProjectionOptions.PdfOptions` is not read.

The report carries the page-qualified diagnostics of the
`VisioDrawingConversionReport` and of PDF composition. `LossPolicy =
OfficeLossPolicy.Fail` on `VisioPdfExportOptions` is the one loss switch and rejects reported loss
before the destination is written; setting it on the nested drawing or projection options throws. A strict
failure throws `OfficeConversionException`, whose `Report` keeps the source
report and its page-qualified diagnostics, and leaves the destination unchanged.
These checks also reject the declared text-layout approximations. Stencil
masters need explicit instantiation on a page before diagram conversion. This
contract does not establish Microsoft Visio open/edit/save acceptance.

## Semantic report

`SemanticReport` mode produces searchable diagram text and topology through the
shared `OfficeDocumentModel` instead of the drawing. Its report identifies
semantic fallback rather than claiming native Visio page appearance. Select it
explicitly; loaded VDX, VSX and VTX documents use the same conversion path. To
include a raster diagram preview alongside the searchable semantic content:

```csharp
VisioDocument diagram = VisioDocument.Load("architecture.vdx");
OfficeConversionReport report = diagram.SaveAsPdf("architecture.pdf", new VisioPdfExportOptions {
    Mode = VisioPdfProjectionMode.SemanticReport,
    SourceName = "architecture.vdx",
    VisioOptions = new VisioDocumentProjectionOptions {
        IncludePngPreviewAssets = true,
        PreviewImageOptions = new VisioImageExportOptions {
            Scale = 1,
            LayerMode = VisioLayerRenderMode.Printable
        }
    }
});

foreach (var diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

PNG previews use visible screen layers by default. The example selects printable layers independently of screen visibility. Semantic text and topology still include hidden content; preview selection does not filter searchable PDF content. See the [layer-selection contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.visio-guide.md#layer-selection-in-previews) for groups, connectors and multiple memberships.

PNG previews render the supported [embedded-image profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.visio-guide.md#legacy-visio-xml),
including crop offsets, master inheritance and group transforms. PDF composition
reduces oversized previews proportionally to fit the configured page content
area. The embedded raster retains its pixels unless the configured image
optimization policy changes them.

Preview diagnostics reach the neutral model, Reader and PDF report with their
source page, preview kind and fidelity category. Unsupported foreign objects
remain visible placeholders and report omission; bitmap header normalization
is informational. Raster allocation limits and cancellation apply during
preview generation. SVG previews remain assets listed as metadata by the PDF
projection; they are not embedded as vector page content.

`SemanticReport` produces a semantic PDF with optional raster previews. It does not reproduce
native Visio page layout, create editable PDF diagram objects, or establish
Microsoft Visio open/edit/save acceptance.

## Dependency footprint

- `OfficeIMO.Core` owns the neutral document model, Drawing scenes, font resources and geometry contracts.
- `OfficeIMO.Visio` owns diagram inspection, preview rendering and projection into those models.
- `OfficeIMO.Pdf` owns loss-aware PDF composition.
- `OfficeIMO.Reader.Visio` and `OfficeIMO.Reader.Pdf` are not dependencies.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 1 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Visio.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
