# OfficeIMO.ChartForgeX.Markdown

Render native ChartForgeX, Mermaid and draw.io fences as static images in OfficeIMO Markdown workflows. The adapters use ChartForgeX for parsing, layout, SVG and PNG rendering. OfficeIMO handles document and image placement.

Reference this package in applications that need static diagrams. Each language has its own opt-in registration.

## Install

```sh
dotnet add package OfficeIMO.ChartForgeX.Markdown
```

Add the converters for the destinations used in the examples:

```sh
dotnet add package OfficeIMO.Word.Markdown
dotnet add package OfficeIMO.Markdown.Pdf
dotnet add package OfficeIMO.Markup.PowerPoint
```

## Native ChartForgeX fences

Use `ChartForgeXMarkdownAdapter` for `chartforgex <kind> v1` blocks. The supported kinds are `chart`, `timeline`, `table`, `flow`, `sequence`, `topology` and `architecture`. For example, this block embeds a bar chart.

~~~markdown
```chartforgex chart v1 {#orders type=bar title="Orders by region"}
labels North South
values 12 3
```
~~~

Register the transforms together for a mixed report. Each adapter handles its own fences, including those inside quotes and lists.

~~~csharp
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Word.Markdown;

var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
reader.DocumentTransforms.Add(ChartForgeXMarkdownAdapter.CreateTransform(
    diagnostic: item => Console.WriteLine($"Line {item.Line}. {item.Message}")));
reader.DocumentTransforms.Add(MermaidMarkdownAdapter.CreateTransform());
reader.DocumentTransforms.Add(DrawioMarkdownAdapter.CreateTransform());
var report = MarkdownDocument.Parse(markdown, reader);
using var word = report.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
word.Save("report.docx");
~~~

Call `ChartForgeXMarkdownAdapter.Materialize(document)` on an existing document, or `ChartForgeXMarkdownAdapter.ConfigureHtml(options)` for static HTML. The default image is SVG. Pass `OfficeImageExportFormat.Png` to the transform or materializer for a raster image. Invalid blocks keep their source. Diagnostics use the original Markdown line numbers. Static images preserve the visual snapshot. Interactive table controls and scenario playback require a ChartForgeX host.

## Draw.io files and fences

Add the draw.io transform to the Markdown reader options. The fence contains the XML from a `.drawio` file. Use the plain or compressed draw.io XML saved by diagrams.net.

~~~csharp
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Word.Markdown;

var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
reader.DocumentTransforms.Add(DrawioMarkdownAdapter.CreateTransform(
    diagnostic: item => Console.WriteLine($"{item.Code} at line {item.Line}. {item.Message}")));
var document = MarkdownDocument.Parse(markdown, reader);

using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
word.Save("review.docx");
document.SaveAsPdf("review.pdf");
~~~

Use a fence with language `drawio`. Add `page=review` to select the page ID or `page="Review steps"` to select a unique page name. Selection is required when the XML has multiple pages. An invalid document or page selection leaves the original fence in the document and reports a diagnostic. When ChartForgeX can render a page with approximations, the transform includes the image and reports the affected features. The transform preserves captions and supplies alternative text from the rendered page.

SVG is the default. Pass `OfficeImageExportFormat.Png` when the destination requires a raster image. Call `DrawioMarkdownAdapter.ConfigureHtml(options)` for static HTML through `OfficeIMO.MarkdownRenderer`. The draw.io and Mermaid registrations can share the same options.

Use the same transform for Office Markup presentations. Pass `DrawioRenderOptions` to `CreateTransform`, `Materialize`, or `ConfigureHtml` when a diagram needs caller-supplied named stencil definitions. Register local libraries in the order they should be searched.

~~~csharp
using ChartForgeX.Drawio;
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;

var renderOptions = new DrawioRenderOptions();
renderOptions.StencilLibraries.Add(DrawioStencilLibrary.Parse(
    File.ReadAllText("network-stencils.xml"), "mxgraph.network"));

var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
reader.DocumentTransforms.Add(DrawioMarkdownAdapter.CreateTransform(
    diagnostic: item => Console.WriteLine($"{item.Code} at line {item.Line}. {item.Message}"),
    renderOptions: renderOptions));
var parsed = OfficeMarkupParser.Parse(markdown, new OfficeMarkupParserOptions {
    Profile = OfficeMarkupProfile.Presentation,
    MarkdownOptions = reader
});
using var presentation = parsed.Document.ToPowerPoint(new MarkupPowerPointExportOptions {
    MermaidDiagramsAsImages = false
});
presentation.Save("review.pptx");
~~~

A transform or HTML registration takes a snapshot of the render settings and stencil library order. Set `RequireLossless` to keep the authored fence and report an error if the renderer encounters a fidelity loss.

For a standalone diagram, reference `ChartForgeX.Drawio` to load and render the source, and the ChartForgeX package for each format you write (`OfficeIMO.Word.ChartForgeX`, `OfficeIMO.Pdf.ChartForgeX`, `OfficeIMO.Visio.ChartForgeX`) to place the rendered page. `DrawioDocument.Load` reads native draw.io XML (`.drawio` or `.xml`) and SVG or PNG exports saved with **Include a copy of my diagram** enabled.

~~~csharp
using ChartForgeX.Drawio;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.ChartForgeX;
using OfficeIMO.Visio.ChartForgeX;
using OfficeIMO.Word;
using OfficeIMO.Word.ChartForgeX;

using var source = File.OpenRead("review.png");
var diagram = DrawioDocument.Load(source);
diagram.Save("review.drawio");
var page = diagram.Pages.Single(page => page.Id == "review").Render();

using var report = WordDocument.Create("review.docx");
report.AddParagraph().AddVisualArtifact(page.Artifact);
report.Save();

using var pdf = PdfDocument.Create(_ => { });
pdf.AddVisualArtifact(page.Artifact).Save("review.pdf");

var visio = page.Topology.ToInterchangeEnvelope().ToVisio(new OfficeVisioVisualOptions {
    PageName = "Review steps",
    LayoutMode = OfficeVisioVisualLayoutMode.Preserve,
    UseNativeShapeGroups = true
});
visio.Document.Save("review.vsdx");
~~~

Use `diagram.Save(...)` to keep an editable draw.io XML file alongside the Office outputs, or `diagram.ToXml()` to read the editable XML. The Word and PDF examples place the rendered page.

The Visio example produces editable shapes, native groups and glued connectors for the supported topology subset. Inspect `visio.Report` for Visio-specific approximations and omissions. Call `page.ThrowIfLoss()` to reject warnings from draw.io before placement. See [OfficeIMO.Visio.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Visio.ChartForgeX/README.md) for the Visio options and [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for sizing and vector fallback policies.

## Word and PDF

Materialize a parsed Markdown document before exporting it:

```csharp
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Word.Markdown;

var document = MermaidMarkdownAdapter.Materialize(
    MarkdownDocument.Parse(markdown), diagnostic: diagnostic => Console.WriteLine(diagnostic.Message));

using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
word.Save("report.docx");
document.SaveAsPdf("report.pdf");
```

Diagrams are embedded as SVG by default: PDF draws each one as vector content, and Word stores the SVG together with a PNG fallback picture for older Word versions and other viewers. Pass `OfficeImageExportFormat.Png` for consumers that handle SVG poorly, such as HTML email or document import services. The transform replaces Mermaid fences with embedded images, including fences inside lists, quotes and other Markdown containers. The Word example uses the existing context-width image policy so wide diagrams fit the page, including list and quote indentation. It preserves captions and supplies alternative text from the rendered artifact. Other fence languages remain unchanged. Invalid or unsupported diagrams retain their source fence and report diagnostics through the supplied callback.

For a converter that accepts `MarkdownLoadOptions`, add `MermaidMarkdownAdapter.CreateTransform()` to `DocumentTransforms`. Each application renders its own document, so the same transform can be reused.

## Static HTML

```csharp
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.MarkdownRenderer;

var options = new MarkdownRendererOptions();
MermaidMarkdownAdapter.ConfigureHtml(options);
string body = MarkdownRenderer.RenderBodyHtml(markdown, options);
```

Each diagram is an SVG image embedded through a data URI. This isolates SVG identifiers when the same diagram appears more than once and keeps the output deterministic. Images fit their container, captions remain visible, and failed diagrams remain ordinary code fences. The adapter disables Mermaid's browser runtime; other renderer plugins retain their own settings.

## Word and PowerPoint markup

Register the same image transform on the OfficeIMO Markup parser. The Word and PowerPoint exporters accept the resulting embedded images:

```csharp
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;

var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
reader.DocumentTransforms.Add(MermaidMarkdownAdapter.CreateTransform());
var parsed = OfficeMarkupParser.Parse(markdown, new OfficeMarkupParserOptions {
    Profile = OfficeMarkupProfile.Presentation,
    MarkdownOptions = reader
});
using var presentation = parsed.Document.ToPowerPoint(new MarkupPowerPointExportOptions {
    MermaidDiagramsAsImages = false
});
presentation.Save("report.pptx");
```

The parser preserves transformed fences within list items, slide bodies and directive columns (`::column`, `::left` and `::right`). Text-only presentation layouts use the normal block renderer when a list contains images or other nested content.

For Word markup, reference the `OfficeIMO.Markup.Word` project from the repository (it is not published as a package), select `OfficeMarkupProfile.Document`, then call `parsed.Document.ToWord()`. Word markup fits unsized embedded images to the current section and honors explicit image dimensions. `MarkupWordExportOptions.AllowDataUriImages` and `MaxDataUriImageBytes` control embedded images.

The PowerPoint exporter embeds the generated image bytes in process, preserves their aspect ratio and alternative text, and includes image captions. With the default SVG format, the slide picture is the SVG itself, without a PNG fallback; pass `OfficeImageExportFormat.Png` to `CreateTransform` when the presentation must open in PowerPoint versions or viewers without SVG support. PNG, JPEG and SVG data URI images are enabled by default, with a 16 MiB decoded-image limit. Set `MarkupPowerPointExportOptions.IncludeDataUriImages` or `MaxDataUriImageBytes` to apply a stricter policy. Existing file-path access rules continue to apply to file images.

## Rendering limits

The supported grammar and static approximations belong to [ChartForgeX's Mermaid support matrix](https://github.com/EvotecIT/ChartForgeX/blob/main/docs/mermaid-support-matrix.md). Source diagnostics refer to the Markdown input being parsed; nested OfficeIMO markup fragments have their own source locations. Unsupported source settings are reported by the renderer.

Core OfficeIMO converters can be used without the optional diagram adapter.

For editable Visio output, connectors attached to a topology group stay glued to the group after saving. When a group has no members or group projection is disabled, an invisible shape retains the connection point. Native Visio shapes can differ from the original artwork. Check the conversion report for details.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.MarkdownRenderer`.
- External dependencies: `ChartForgeX.Markup.Mermaid` and `ChartForgeX.Drawio`.
- License: MIT.
