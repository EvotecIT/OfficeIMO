# OfficeIMO.PowerPoint.OpenDocument

Explicit conversion between `OfficeIMO.PowerPoint` presentations and native `OfficeIMO.OpenDocument` presentations: `ToOdp`/`SaveAsOdp` with `PowerPointOdpExportOptions`, and `ToPowerPoint`/`SaveAsPowerPoint` with `OdpPowerPointExportOptions`.

```csharp
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO;

using PowerPointDocument presentation = PowerPointDocument.Load("deck.pptx");
OfficeConversionReport report = null!;
using OdpDocument converted = presentation.ToOdp(new() { OnReport = r => report = r });
converted.Save("deck.odp");

foreach (var mapping in ((OdfConversionReport)report).Mappings) {
    Console.WriteLine($"{mapping.Feature}: {mapping.Status} ({mapping.Count})");
}
```

The adapter maps slide size and order, hidden slides, text boxes, ordered mixed text/run/hyperlink content, common run formatting, images, tables and merges, basic shapes, opaque solid backgrounds, common transitions, and plain speaker notes. PPTX-to-ODP conversion also retains each slide's master and layout association, direct RGB master backgrounds without effects, and common title, subtitle, body, and object placeholder roles. ODP-to-PPTX conversion retains those placeholder roles and flattens inherited master backgrounds onto the affected slides. An unsupported slide background override or hidden master background does not expose the mapped master color as the slide's own background. Equations become text on one line, which the report lists as approximated. Nested inline markup without an exact typed mapping is flattened with an explicit approximation. Placeholder indexes, theme or effect shape appearance, table and cell styles, media, note drawings and tables, explicit shape stacking, automatic advance timing, advanced animations, unsupported transition families, and other detected features remain in the conversion report as loss. PPTX-to-ODP conversion also reports pictures and shapes without text on masters and layouts, shapes other than rectangles, ellipses and lines, and lines that run left or up. Set the conversion options' `LossPolicy` to `OfficeLossPolicy.Fail` when approximated, skipped, or unsupported content must reject the conversion.

PPTX-to-ODP conversion keeps groups and the text in them, alternative text, and comments with their replies. SmartArt becomes a group of ordinary shapes, and a chart becomes a picture whose description holds its words. A chart or diagram that cannot be drawn becomes a text box. Text of the master and layout is written on each slide that shows it, and placeholders without a position of their own use the one from their layout.

Tables keep their column widths, row heights, cell fills and borders in both directions, ODP cells also take them from the row and the table template, and text keeps its vertical position and margins in its box. PPTX-to-ODP conversion writes freeform shapes with one path as paths, keeps the rotation of shapes, text boxes and pictures, cell margins and the opacity of fills and lines, and writes the colors of the table style and theme as plain colors, and a gradient fill as its first color. White text without a fill or dark slide background behind it is written without a color, so that it stays readable. PowerPoint underlines every link in an ODP file, also one whose style says that it has no underline.

Bullets, numbers, levels, indents, the space before and after paragraphs and the line spacing are kept in both directions, in text boxes and in table cells. PPTX-to-ODP conversion writes the ones a slide takes from its layout or master too, together with the font, size, bold, italic and capitals of its text, and gives links the color of the theme unless they keep the color of their text. Picture bullets, right margins, tab stops and numbering schemes that ODF doesn't have are in the conversion report.

ODP-to-PPTX conversion keeps text wherever a slide can hold it. Text in shapes, connectors, lines and pictures stays in a PowerPoint shape or a text box, and custom shapes keep their outline as freeform shapes. Lines keep their dashes and arrowheads, fills their gradient and transparency, lists their labels and indents, and turned shapes their angle. Members of a group are transferred one by one. Pictures and shapes of the master page appear on each slide that uses it, and slides keep solid, gradient and picture backgrounds. Footers, fixed dates and slide numbers appear as text boxes on each slide that shows them. Formulas, charts and form fields without a picture become text boxes with their words. Comments become PowerPoint comments, and shape titles and descriptions become alternative text. Slide headers have no place in PowerPoint and are reported.

The report also identifies authored handout masters and slide-show settings, non-text placeholder roles, custom placeholder prompts and extensions, speaker-note placeholder appearance and text formatting, authored presentation thumbnails, run hyperlink flags, decorative shape markers, ODP custom shows, and typed ODP table-cell values that this conversion subset cannot retain.

Raster picture crops use the embedded pixel dimensions and horizontal and vertical resolution recognized by the shared image reader, with 96 DPI when resolution is absent. JPEG crop geometry uses JFIF density; without physical JFIF density it uses 96 DPI on both axes, even when Exif stores resolution. JPEG crop lengths calculated from Exif resolution have not been validated. Resizing the picture frame preserves the selected source region.

Negative crop offsets, collapsed source regions, malformed crop values, cropped SVG images, and unavailable intrinsic dimensions remain explicit conversion losses. For image formats supported by the PowerPoint image model, these crops are omitted while the image bytes and frame bounds are retained. Crops that collapse after rounding to either format's stored precision are also omitted.

## Install

```sh
dotnet add package OfficeIMO.PowerPoint.OpenDocument
```

## Page images

The adapter renders ODP through its existing visual owner, retaining source conversion diagnostics. `ToImages`/`ToImagesAsync` return rich encoded results; `SaveAsImages`/`SaveAsImagesAsync` save them with shared limits, cancellation and file-conflict policy.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;

using var source = OdpDocument.Load("input.odp");
var options = new OdpImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = 1.5 };
IReadOnlyList<OfficeImageExportResult> images = source.ToImages(options);
OfficeConversionReport saved = await source.SaveAsImagesAsync("pages", options);
```

See the [shared image options, selection and diagnostics](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.image-export.md).

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.PowerPoint` and `OfficeIMO.OpenDocument`; the adapter owns feature mapping and fidelity reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 2 | 0 | 0 | 0 | 0 |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.PowerPoint.OpenDocument` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
