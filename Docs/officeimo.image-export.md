# OfficeIMO image export

OfficeIMO image export is a first-party, dependency-free pipeline shared by Drawing, Excel, Word, PowerPoint, HTML, email, EPUB, OneNote, Visio, PDF, and OpenDocument adapters.

## Ownership

`OfficeIMO.Core` owns the reusable contract, with result types in `OfficeIMO` and rendering services in `OfficeIMO.Drawing`.

- PNG, JPEG, TIFF, SVG, and WebP encoding;
- validated `OfficeImageExportResult` metadata;
- output scale (`Scale = 1` is 96 DPI) and raster density metadata;
- caller-supplied TrueType fonts and shared substitution diagnostics;
- source-image decoding and caller-codec fallback;
- per-image and aggregate safety limits;
- diagnostic acceptance policy;
- streaming batches, cancellation, progress, bounded concurrency, filenames, and save conflicts.

Document packages own selection, pagination, layout, and source semantics. ODT/ODS/ODP reuse Word/Excel/PowerPoint; EPUB and email reuse HTML; paged text adapters reuse PDF. An adapter must not introduce another encoder, font resolver, batch engine, or visual layout brain.

## Dependency Rule

Product rendering paths may use the libraries already owned by their document package and `OfficeIMO.Core`. They must not add Office automation, browser screenshots, native PDF rasterizers, System.Drawing, Skia, ImageSharp, commercial renderers, or another output encoder.

External renderers are allowed only as optional test references. They are not part of product output.

## Typical Use

```csharp
OfficeConversionReport preview = presentation.Slides[0].SaveAsImage("preview.png",
    new PowerPointImageExportOptions {
        Scale = 1.5,
        LossPolicy = OfficeLossPolicy.Fail,
        FileConflict = OfficeFileConflictPolicy.Rename,
        Format = OfficeImageExportFormat.Png
    });

Console.WriteLine(preview.OutputPath);
```

For a production batch, save without retaining earlier encoded image payloads:

```csharp
using var cancellation = new CancellationTokenSource();
OfficeConversionReport saved = await document.SaveAsImagesAsync("pages",
    new ExcelImageExportOptions {
        Scale = 300D / 96D,
        MaxOutputs = 500,
        MaxTotalRasterPixels = 250_000_000,
        MaxOutputBytes = 512L * 1024 * 1024,
        MaxDegreeOfParallelism = 4,
        Progress = new Progress<OfficeProgress>(progress =>
            Console.WriteLine($"{progress.Stage}: {progress.CompletedCount}")),
        FileConflict = OfficeFileConflictPolicy.Fail,
        LossPolicy = OfficeLossPolicy.Fail
    }, cancellation.Token);
```

Add TrueType faces to `options.Fonts` when typography must not depend on installed fonts. A missing requested face reports `font-family-substitution`; `LossPolicy = OfficeLossPolicy.Fail` rejects the diagnosed approximation. Word uses `WordImageExportOptions` from the `OfficeIMO.Word.Pdf` package, Excel uses `ExcelImageExportOptions`, and PowerPoint uses `PowerPointImageExportOptions`. All paged adapters accept `OfficeImageExportOptions.PageSelector` for ordered one-based surface selection, including repetitions; worksheets, Visio pages and OneNote pages can also be selected by name or title. Hidden-content policies still apply. A surface is a worksheet for Excel, a chapter for EPUB, and a page or slide for paged documents; an EPUB chapter may produce multiple laid-out pages.

## Results and selection

`ToImage` returns one `OfficeImageExportResult`. `ToImages` returns a list in selection order. Read `Bytes`, `Width`, `Height`, `MimeType`, `Source` and `Diagnostics` from each result. Set `OnReport` on the options to receive the synchronous conversion report.

`ToImageAsync` and `ToImagesAsync` return the encoded result or list in `Value` and the conversion evidence in `Report`. These async methods leave `OnReport` unused. To write a batch without holding every image in memory, use `SaveAsImages` or `SaveAsImagesAsync`.

```csharp
OfficeImageExportResult image = presentation.Slides[0].ToImage();
byte[] png = image.Bytes;
OfficeConversionReport findings = image.CreateReport();

var options = new PowerPointImageExportOptions {
    Format = OfficeImageExportFormat.Png,
    PageSelector = OfficePageSelector.Parse("last,1,last"),
    Scale = 1.5
};
IReadOnlyList<OfficeImageExportResult> ordered = presentation.ToImages(options);
```

`OfficePageSelector` lives in Core and uses the existing range/exclusion grammar: `1-3`, `last`, `odd`, `even`, `!2`, and descending `5..2`. A supplied selector is resolved before rendering selected surfaces; `MaxOutputs` still bounds output. Singular operations use their explicit page or object selection.

## Source Bridges

The direct bridges retain the source conversion evidence:

```csharp
IReadOnlyList<OfficeImageExportResult> slides =
    odp.ToImages(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Png });

OfficeConversionReport chapters = await epub.SaveAsImagesAsync("chapters",
    new EpubImageExportOptions {
        Mode = HtmlRenderMode.Paged,
        Scale = 1.5,
        Format = OfficeImageExportFormat.Png
    });

OfficeImageExportResult message = (await email.ToImageAsync(
    new EmailImageExportOptions {
        Mode = HtmlRenderMode.Continuous,
        Format = OfficeImageExportFormat.Png
    })).Value;
```

Load EPUB with `IncludeRawHtml = true` and `IncludeResourceData = true` for the best result. Email resolves allowed CID/content-location MIME resources through the HTML resource pipeline. ODT/ODS/ODP diagnostics are attached to the resulting Word/Excel/PowerPoint image diagnostics.

RTF images live in `OfficeIMO.Rtf.Pdf`, and MHTML images in `OfficeIMO.Mhtml.Pdf`; both preserve their PDF conversion evidence before image encoding. ODT, ODS and ODP expose `ToImages`, `ToImagesAsync`, `SaveAsImages` and `SaveAsImagesAsync` from the Word, Excel and PowerPoint OpenDocument adapters. ODG, XPS, Publisher and DjVu expose the same batch operations from their native format packages. DjVu SVG embeds the native raster rather than reconstructing vector artwork. Project image operations accept an explicit `ProjectView`; constructing a schedule requires a project calendar. Access tables are data, and do not imply a page renderer for Access forms or reports.

The package capability catalog lists library routes. `OfficeConverter.Routes` lists only routes executable by that front door and registered adapters. A catalog image route does not imply that the single-file `OfficeConverter.Convert` creates a page directory or ZIP; call the owning format's `ToImages` or `SaveAsImages` API.

## Encoder and SVG output

PNG and lossless WebP default to `OfficeImageEncodingEffort.Balanced`. Set `options.RasterEncoding.Png.Effort` or `.Webp.Effort` to `Fast` for lower encode cost or `Smallest` for exhaustive candidate searches. All levels retain exact pixels. `PdfPageImageExportRequest.RasterEncoding` passes the same settings through Workflows and snapshots them before execution.

PNG optimal encoding selects exact grayscale, grayscale-alpha, RGB, RGBA, or indexed samples and writes sRGB color information. Use the metadata-aware raster encoder for an ICC profile and native density. JPEG defaults to optimized Huffman tables at quality 85 and 4:4:4; progressive and 4:2:0 remain explicit settings. TIFF adds `OfficeTiffCompression.CcittGroup4` for exact opaque black/white sources. WebP streams share the bounded lossless compressor instead of always writing literals. The [Core README](../Sources/OfficeIMO.Core/README.md) describes these APIs and their resource limits.

SVG embeds non-interpolated rasters as `<image>` with pixelated sampling hints instead of expanding each pixel into rectangles. Output pixel dimensions follow the raster rounding rule. Soft-mask transfer tables and text outline strokes retain their Drawing paint semantics.

Set `OfficeImageExportOptions.SvgTextAsPaths = true` to draw SVG text as outlines of the registered fonts. The outlines come from the raster renderer, so wrapped, justified, rotated, decorated, vertical, right-to-left, rich and mixed-font text has the same line breaks and positions as a PNG of the same drawing. That includes the raster limits: a single line that is too long ends with an ellipsis, and very small text is drawn at least 6 pixels high. An export at a scale below 1 is laid out at scale 1. Excel sheets apply the option to cells, page headers and footers, comments, shapes, charts and SmartArt. Outlined cells end where the PNG text ends, without an ellipsis, and leave out the letters they hide. The SVG of a sheet defines each letter shape once and refers to it with `<use>`, which keeps large sheets small. Scripts such as Devanagari are shaped by your `TextShapingProvider`, or by the built-in shaper when you set none. Vertical text needs a provider with vertical metrics; without one its letters are stacked and the export reports `TextShapingFallback`, as raster output does. Each text block keeps its text as an accessibility label, links stay links, and fonts that no `<text>` uses are left out. A block stays text with its font when some of its characters have no outline in a registered font, when it uses bitmap or SVG emoji, or when its script can't be shaped. This is not an editable-text export.

SVG files whose text stays text embed the registered fonts it uses, each once and reduced to the glyphs the text needs. The subset keeps the font's own shaping tables and includes the ligatures, joined letters, conjuncts, marks and color layers that the text can reach, so a browser draws the same page as with the whole font, also when the font isn't installed, and the text can still be selected and searched. A few fonts are embedded whole: those whose licence forbids subsetting, font collections, symbol fonts, fonts with Apple or Graphite shaping tables, and any other font that cannot be made smaller this way. Fonts whose licence forbids embedding are only named. When you change the text of an exported SVG, characters that weren't in it before may be missing from its fonts.

## Current Limits

- Word pagination is estimated rather than Microsoft Word-exact.
- PDF rendering is strongest for OfficeIMO-generated PDFs; arbitrary producer features remain capability-diagnosed.
- Static image export does not preserve animation or multi-frame input.
- Complex TIFF/WebP/SVG input variants use a caller codec or a diagnosed visible fallback.
- Exact cross-machine typography requires caller-supplied font data.
- Raster transcoding carries supported ICC and EXIF profiles through `OfficeRasterEncodingOptions.Metadata`; this does not imply automatic color conversion or source metadata preservation by every document adapter.

Open fidelity and proof work is tracked in [ROADMAP.md](ROADMAP.md), mainly under images, charts, PDF, Word, Excel and PowerPoint. Additional output formats and package-local copies of the shared engine are outside the current contract.
