# OfficeIMO.ChartForgeX

`OfficeIMO.ChartForgeX` converts any ChartForgeX `VisualArtifact` into an `OfficeVisualConversionResult`: SVG or PNG placement bytes, an `OfficeDrawing` scene, dimensions in points, accessible text and a fidelity report. It depends only on `OfficeIMO.Core` and ChartForgeX 5.0.0, so it pulls in no document engine.

Install the package for the format you write. Each one depends on this package and on its own engine only, and the engines do not depend on ChartForgeX:

| Package | Use it to |
| --- | --- |
| `OfficeIMO.Word.ChartForgeX` | Place a visual in a Word paragraph |
| `OfficeIMO.Excel.ChartForgeX` | Place a visual at a cell or fitted to a worksheet range |
| `OfficeIMO.PowerPoint.ChartForgeX` | Place a visual on a slide or fitted to a layout box |
| `OfficeIMO.Pdf.ChartForgeX` | Add a visual to PDF flow content |
| `OfficeIMO.Visio.ChartForgeX` | Project topology, flow and sequence diagrams into editable Visio |

Add `ChartForgeX.Visuals` when producing factual tables, canvases, or watermark decoration. Add `ChartForgeX.Stories` when composing stories or animation scenes; GIF and APNG encoding is available in the ChartForgeX core package. Both optional producers can supply a common static artifact; the bridge itself keeps a core-only ChartForgeX dependency.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.ChartForgeX
```

The format packages bring it in, so install it on its own only when you need the conversion without placing it in a document, for example for an `OfficeDrawing` pipeline.

## Supported destinations

All five destinations accept a `VisualArtifact` and run offline without Office or a browser. Chart and diagram artifacts can go to Word, Excel, PowerPoint and PDF. Editable Visio requires a supported diagram family.

For a draw.io source file, see how to render a page and place it in Word or PDF, or project its editable graph into Visio. [draw.io files and fences](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX.Markdown/README.md#drawio-files-and-fences)

| Destination | Package and call | What is placed | Fallback |
| --- | --- | --- | --- |
| Word (.docx) | `OfficeIMO.Word.ChartForgeX`: `paragraph.AddVisualArtifact(artifact)` | SVG picture with a PNG fallback image for older readers | PNG picture when SVG import is incomplete |
| Excel (.xlsx) | `OfficeIMO.Excel.ChartForgeX`: `sheet.AddVisualArtifact("B4:I18", artifact)` | SVG picture with a PNG fallback image, fitted to the range | PNG picture when SVG import is incomplete |
| PowerPoint (.pptx) | `OfficeIMO.PowerPoint.ChartForgeX`: `slide.AddVisualArtifact(artifact, layoutBox)` | SVG picture with a PNG fallback image, fitted to the box | PNG picture when SVG import is incomplete |
| PDF | `OfficeIMO.Pdf.ChartForgeX`: `content.VisualArtifact(artifact)` | A drawing with vector paths and PDF text where supported | Embedded PNG when SVG import is incomplete or the drawing uses a non-normal blend mode or a soft mask |
| Visio (.vsdx) | `OfficeIMO.Visio.ChartForgeX`: `artifact.ToVisio()` | Native editable shapes and connectors, see the [Visio package](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Visio.ChartForgeX/README.md) | None: unsupported families throw `NotSupportedException` |

The default `OfficeVisualSvgPolicy.RasterizeWhenNeeded` prefers vector output. `Report.Diagnostics` records rasterization during SVG import. The PDF placement step can also rasterize for the effects listed above, after the conversion report is created. Set `LossPolicy = OfficeLossPolicy.Fail` on the options to reject either fallback with an `OfficeConversionException`. In Word, Excel and PowerPoint, a non-decorative picture uses the artifact title, or its ID when the title is empty, and preserves its accessible description when supplied.

The [document delivery example](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX.Examples/README.md) writes all five formats from one light and dark chart, topology and flow diagram. Its tests reopen each saved file with OfficeIMO's readers, check that every visual is present and that the Word, Excel and PowerPoint packages validate without errors.

## Produce a portable PDF chart drawing

Use `OfficeVisualSvgPolicy.PreserveVector` with `LossPolicy = OfficeLossPolicy.Fail` when producing a chart for the JavaScript PDF drawing block. Add the same licensed static TrueType faces to `OfficeVisualConversionOptions.Fonts` before conversion so SVG text measurement uses the faces registered during chart preparation. Call `conversion.Report.ThrowIfLoss()`, then pass `conversion.Drawing` to `OfficeDrawingPortableExporter.TryExportJson` in `OfficeIMO.Core` with the selected font family. The JavaScript consumer loads those same faces separately.

This route uses the existing .NET SVG importer and canonical drawing model. The portable export rejects unsupported paint, fonts and text layout instead of dropping labels or substituting a raster image. See the [portable drawing profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.core-guide.md#portable-report-drawings) for its limits.

## Reuse a conversion and inspect fidelity

The bridge returns an `OfficeVisualConversionResult` containing:

- SVG or PNG placement bytes for Word, Excel, and PowerPoint, according to the selected SVG policy;
- an `OfficeDrawing` scene for PDF and drawing pipelines;
- dimensions normalized to points;
- accessible text, metadata-ready regions, and a typed fidelity report.

The `AddVisualArtifact` calls below come from the Word, Excel, PowerPoint and PDF packages (`VisualArtifact` on PDF content); each accepts either the artifact or a converted result.

```csharp
OfficeVisualConversionResult visual = artifact.ToOfficeVisual(
    new OfficeVisualConversionOptions { Width = OfficeLength.Points(420) });

paragraph.AddVisualArtifact(visual);
sheet.AddVisualArtifact(2, 2, visual);
slide.AddVisualArtifact(visual, OfficeLength.Points(36), OfficeLength.Points(72));

content.VisualArtifact(visual);

// Change placement size without rendering or importing the source again.
slide.AddVisualArtifact(visual.WithSize(OfficeLength.Points(300)), OfficeLength.Points(36), OfficeLength.Points(72));
foreach (var diagnostic in visual.Report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

When you insert an artifact directly, set `OnReport` on the options to receive its fidelity report. `Report.ThrowIfLoss()` rejects reported approximations and omissions.

The default `RasterizeWhenNeeded` policy preserves appearance with vector output when supported and PNG fallback when SVG import is incomplete. Fallback remains a reported approximation, with loss of vector editability. Choose `PreserveVector` to keep the imported vector scene and report unsupported features. With `LossPolicy = OfficeLossPolicy.Fail`, an incomplete vector conversion throws instead. Word, Excel, and PowerPoint use the selected placement payload; PDF uses the converted `OfficeDrawing` scene.

Prepared artifacts retain their resolved viewport and accessible text. The default `Dpi` is 96, so one CSS pixel is 0.75 points; a different `Dpi` changes that scale, while `Width` or `Height` can set the document size explicitly. Raster DPI metadata does not change the chosen placement size.

Choose a viewport and typography for the intended document size before preparing the visual. Reducing a wide chart to a small picture also reduces every label. `OfficeVisualDocumentStyle.Default.CreateContext(width, height)` supplies readable document typography at that size; its font and point sizes are also available for surrounding headings and captions. A custom style can change that scale, while a supplied `VisualTheme` retains the shared palette and geometry. The [document delivery example](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX.Examples/README.md) demonstrates light/dark charts, repeated placements, saved-file previews and editable topology fidelity across the five document formats.

Document contexts use 18-point padding for ordinary charts. For compact visuals such as a 64 × 18-point sparkline, padding scales down to a quarter of the shorter side so the plot retains usable space.

## SVG-producing surfaces

Every CFX surface that emits SVG can use the flat Office placement path, even when it does not expose a typed artifact envelope. Wrap the generated markup in `OfficeVisualSource`:

```csharp
OfficeVisualConversionResult visual = new OfficeVisualSource(canvas.ToSvg()) {
    Id = "release-overview",
    Title = "Release overview",
    AltText = "Release readiness summary with six status tiles."
}.ToOfficeVisual();
```

Apply static watermarks before conversion with the Visuals decorator:

```csharp
artifact.AddWatermarks(VisualWatermark.FromText("Internal"));
OfficeVisualConversionResult visual = artifact.ToOfficeVisual();
```

Decoration retains the semantic model. Native Visio (`OfficeIMO.Visio.ChartForgeX`) reports `WatermarkNotProjected` because its editable page does not project the static watermark layers; the SVG or PNG picture contains them. The same diagnostic and fidelity policy apply when the artifact is passed as an interchange envelope or UTF-8 JSON.
