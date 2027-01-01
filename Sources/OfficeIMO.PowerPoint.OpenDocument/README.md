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

The adapter maps slide size and order, hidden slides, text boxes with ordered runs, links and fields, common run formatting, images, tables and merges, shapes, sounds and videos, slide transitions, animations, comments and speaker notes. What it approximates or leaves out is in the conversion report. Set the conversion options' `LossPolicy` to `OfficeLossPolicy.Fail` when such content must reject the conversion.

**Text.** Bullets, numbers, picture bullets, levels, indents, right margins, tab stops, paragraph spacing and line spacing are kept in both directions, in text boxes, table cells and speaker notes. Text that shrinks to fit its box keeps that setting, and the program that opens the ODP file finds the size again. Slide numbers and dates stay fields; fields that the other format doesn't have keep their text. PPTX-to-ODP conversion also writes the font, size, bold, italic, capitals, bullets and spacing that a slide takes from its layout or master, and gives links the color of the theme unless they keep the color of their text. White text without a fill or dark background behind it is written without a color, so that it stays readable. PowerPoint underlines every link in an ODP file, also one whose style says that it has no underline. Equations become text on one line.

**Shapes.** Shapes keep their outline, angle, text and the place of the text. An outline that cannot be written becomes a rectangle, which the report names. Lines keep their direction, dashes, corners and arrowheads, and fills their gradient, picture and transparency. ODP gradients have two colors, so a gradient with more keeps its first and last one. The lighter and darker parts of shapes such as a cube have one color in ODP. Connectors keep their route but no longer follow the shapes they join. Groups and their text, alternative text and titles are kept. PPTX-to-ODP conversion turns SmartArt into a group of ordinary shapes and a chart into a picture whose description holds its words.

**Masters and layouts.** Pictures, shapes and text that slides show of their master and layout are on an ODP master page, which slides with the same ones share. In the other direction they are on a slide layout. The title, subtitle, body and object placeholders keep their role, and placeholders without a position of their own use the one from their layout. Direct RGB master backgrounds without effects are kept as master backgrounds, and ODP master backgrounds appear on the slides that use them. Placeholder prompts and the styles of masters are not transferred. Footers and fixed dates of ODP files appear as text boxes on each slide that shows them. PowerPoint slides have no headers, so those are reported.

**Sounds, videos and animations.** Embedded and linked sounds and videos keep their data, picture, repetition and mute setting. ODP has no volume, trimming or fading. Entrance, emphasis, exit and motion animations keep their effect, order, length, delay and the click, earlier animation or shape that starts them. Transitions keep their effect, speed and automatic advance; an exact length becomes slow, medium or fast. ODP converted to PDF or pictures reports animations, sounds and videos as left out.

**Tables.** Tables keep their column widths, row heights, cell fills and borders in both directions, ODP cells also take them from the row and the table template, and text keeps its vertical position and margins. PPTX-to-ODP conversion writes the colors of the table style and theme as plain colors.

The report also lists shape effects, theme and placeholder metadata, the appearance and drawings of notes pages, handout masters, slide-show settings, custom shows, hyperlink flags, decorative shape markers, and typed ODP table-cell values, which the conversion cannot keep.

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
