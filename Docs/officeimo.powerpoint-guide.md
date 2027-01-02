# OfficeIMO.PowerPoint guide

This guide covers the `OfficeIMO.PowerPoint` API beyond the common tasks in the [package README](../Sources/OfficeIMO.PowerPoint/README.md), which also shows installation. Exact coverage and limits are in the [generated operation contract](Compatibility/generated/package-operations.md).

## Create a deck


Positions and sizes are `OfficeLength` values. `SlideSize.GetContentBox` gives the area inside a margin, and the `OfficeRect` helpers split it into rows, columns or a title band, so slides line up without hand-computed coordinates:

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

using var deck = PowerPointDocument.Create("Review.pptx");
OfficeRect page = deck.SlideSize.GetContentBox(OfficeLength.Centimeters(1.5));
OfficeRect titleBand = page.TakeTop(OfficeLength.Centimeters(2.5));
OfficeRect body = page.Inset(new OfficeInsets(OfficeLength.Zero, OfficeLength.Centimeters(3.5), OfficeLength.Zero, OfficeLength.Zero));

deck.AddSlide().AddTitle("Quarterly business review", titleBand);

PowerPointSlide agenda = deck.AddSlide();
agenda.AddTitle("Agenda", titleBand);
agenda.AddTextBox(body).AddList(["Results", "Risks", "Decisions", "Next steps"]);
agenda.Notes.Text = "Keep the agenda under two minutes.";

deck.Save();
```

`Create` starts with no slides; each `AddSlide()` adds one.

## Tables and charts from your data


`AddTable` and `AddChart` take any `IEnumerable<T>`, the same way as in Word and Excel, and return the native table or chart:

```csharp
using System.Collections.Generic;
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.PowerPoint;

Region[] regions = [new("North", 5.7m, 0.36), new("South", 4.1m, 0.31), new("West", 2.9m, 0.27)];

using var deck = PowerPointDocument.Create("Regions.pptx");
OfficeRect page = deck.SlideSize.GetContentBox(OfficeLength.Centimeters(1.5));
OfficeRect titleBand = page.TakeTop(OfficeLength.Centimeters(2.5));
IReadOnlyList<OfficeRect> halves = page.Inset(new OfficeInsets(OfficeLength.Zero, OfficeLength.Centimeters(3.5), OfficeLength.Zero, OfficeLength.Zero))
    .SplitColumns(2, OfficeLength.Centimeters(1));

PowerPointSlide slide = deck.AddSlide();
slide.AddTitle("Revenue by region", titleBand);

PowerPointTable table = slide.AddTable(regions);
table.Bounds = halves[0];

slide.AddChart(OfficeChartType.ColumnClustered, OfficeChartData.From(regions, nameof(Region.Name), nameof(Region.Revenue)), new PowerPointChartOptions {
    Title = "Revenue (USD m)",
    Left = halves[1].Left, Top = halves[1].Top, Width = halves[1].Width, Height = halves[1].Height
});

deck.Save();

record Region(string Name, decimal Revenue, double Margin);
```

## Images


```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

using var deck = PowerPointDocument.Create("Logo.pptx");
PowerPointSlide slide = deck.AddSlide();
slide.AddTitle("Northwind Traders");
slide.AddImage("logo.png", left: OfficeLength.Centimeters(2), top: OfficeLength.Centimeters(5),
    width: OfficeLength.Centimeters(6), height: OfficeLength.Centimeters(6));
deck.Save();
```

A picture added several times, for example a logo on every slide, is stored once in the file and shared by the
slides that show it. An SVG picture also keeps one PNG fallback for repeated additions.

## Masters, layouts and connectors


Shapes and placeholders on a slide master or layout show on every slide that uses them. Connectors stay glued to
their shapes when the shapes move.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

using var deck = PowerPointDocument.Create("Flow.pptx");
PowerPointSlideMaster master = deck.SlideMasters[0];
master.AddImage("logo.png", new OfficeRect(OfficeLength.Centimeters(29), OfficeLength.Centimeters(17.5),
    OfficeLength.Centimeters(4), OfficeLength.Centimeters(1.2)));

PowerPointSlideLayout layout = master.AddLayout("Process");
layout.AddPlaceholder(PowerPointPlaceholderType.Title, new OfficeRect(
    OfficeLength.Centimeters(1.5), OfficeLength.Centimeters(1), OfficeLength.Centimeters(31), OfficeLength.Centimeters(2)));

PowerPointSlide slide = deck.AddSlide(layout);
slide.AddTextBox("Approval flow").BindToPlaceholder(PowerPointPlaceholderType.Title);
PowerPointAutoShape draft = slide.AddRectangle(OfficeLength.Centimeters(2), OfficeLength.Centimeters(6),
    OfficeLength.Centimeters(5), OfficeLength.Centimeters(2));
PowerPointAutoShape done = slide.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Centimeters(14),
    OfficeLength.Centimeters(10), OfficeLength.Centimeters(5), OfficeLength.Centimeters(2.5));
slide.AddConnector(draft, done, new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Elbow, EndArrow = OfficeLineMarkerKind.Triangle });
deck.Save();
```

Pictures, tables and charts go into layout placeholders with `BindToPlaceholder` too. The [PowerPoint guide](../Docs/officeimo.powerpoint-guide.md#slide-masters-and-layouts) covers duplicating and removing layouts, adding masters and choosing connection sites.

## Edit an existing deck


```csharp
using OfficeIMO.PowerPoint;

using var deck = PowerPointDocument.Load("Review.pptx");
int replaced = deck.ReplaceAll("Quarterly", "Annual", new PowerPointTextSearchOptions { IncludeNotes = true });
foreach (PowerPointSlide slide in deck.Slides) {
    Console.WriteLine(slide.Notes.Text);
}
deck.Save("Review-annual.pptx");
```

`ReplaceAll` matches ordinally and ignores case by default, like Word and PDF. Use `MatchCase` for case-sensitive matching or `WholeWords` to require word boundaries. Matches in textboxes and tables can span adjacent runs within one paragraph. Replacement text takes the formatting of the run where the match starts. Matches stop at line breaks and dynamic fields. Tables are included by default and speaker notes only with `IncludeNotes`.

For files from outside your organization, load with `PowerPointLoadOptions.UntrustedDefaults`, which rejects macros, embedded objects, ActiveX and external relationships before parsing.

## Compare and combine the edits of two people

`MergeChanges` takes the version both people started from and the other changed copy, and returns a new document with the changes of both. The three inputs stay as they are.

```csharp
using var original = PowerPointDocument.Load("Plan.pptx");
using var anna = PowerPointDocument.Load("Plan-Anna.pptx");
using var ben = PowerPointDocument.Load("Plan-Ben.pptx");

try {
    using PowerPointDocument merged = anna.MergeChanges(original, ben);
    merged.Save("Plan-Merged.pptx");
} catch (OfficeMergeConflictException exception) {
    foreach (OfficeMergeConflict conflict in exception.Conflicts)
        Console.WriteLine($"{conflict.Location}: {conflict.Local} or {conflict.Incoming}");
}
```

Slides and shapes both people added are kept, yours first. Text or a shape both changed is a conflict. In PowerShell, use `Merge-OfficeDocumentChange`.

`ComparePresentation` lists what changed between two versions of a deck:

```csharp
foreach (PowerPointComparisonFinding finding in original.ComparePresentation(anna).Findings)
    Console.WriteLine($"Slide {finding.TargetSlide ?? finding.SourceSlide}: {finding.Message}");
```

## Read large decks slide by slide


`PowerPointSlideReader` reads one slide at a time without loading the presentation model, so memory stays near the size of one slide and the first slide is ready before the rest of the deck is read. Each slide comes with its title, shapes in drawing order with their paragraphs, tables, image references and speaker notes.

```csharp
using OfficeIMO.PowerPoint;

using var reader = PowerPointSlideReader.Open("Review.pptx");
foreach (PowerPointSlideContent slide in reader.ReadSlides()) {
    Console.WriteLine($"{slide.Number}: {slide.Title}");
    foreach (PowerPointTableContent table in slide.Tables) {
        Console.WriteLine($"  Table with {table.Rows.Count} rows");
    }
    foreach (PowerPointImageReference image in slide.Images) {
        Console.WriteLine($"  Image {image.PartUri} ({image.ContentType})");
    }
    if (slide.Notes != null) Console.WriteLine($"  Notes: {slide.Notes}");
}

foreach (PowerPointExtractChunk chunk in reader.ExtractMarkdownChunks(sourcePath: "Review.pptx")) {
    Console.WriteLine(chunk.Markdown);
}
```

`ExtractMarkdownChunks` on the reader returns the same chunks as on a loaded `PowerPointDocument`. Text is read as written on each slide: empty placeholders don't take prompt text from their layout, list markers come from the paragraph itself, and text inside SmartArt and charts isn't read. Pass `PowerPointLoadOptions` to `Open` to apply the same input size, package security and part size limits as a load. Encrypted presentations and binary `.ppt` files need `PowerPointDocument.Load`.

## Save as PDF or images


```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;

using var deck = PowerPointDocument.Load("Regions.pptx");
OfficeConversionReport pdf = deck.SaveAsPdf("Regions.pdf");
Console.WriteLine($"{pdf.ItemsWritten} slides, loss: {pdf.HasLoss}");

File.WriteAllBytes("Regions-1.png", deck.Slides[0].ToImage().Bytes);

int number = 0;
foreach (PowerPointChart chart in deck.Slides.SelectMany(slide => slide.AllCharts)) {
    chart.SaveAsImage($"Regions-chart-{++number}.svg", new OfficeIMO.OfficeChartImageExportOptions {
        Format = OfficeIMO.OfficeImageExportFormat.Svg });
}
```

`slide.AllCharts` includes charts inside groups; `slide.Charts` lists only the charts placed directly on the slide. `chart.ToImage(options)` and `SaveAsImage` render one chart without the rest of the slide, with the same `OfficeChartImageExportOptions` used for Word and Excel charts. The chart keeps its frame size unless `Width` and `Height` are set, colours resolve against the theme of the chart's slide, and the result carries the rendering diagnostics. A chart the shared renderer cannot draw throws `NotSupportedException` with the reason.

## Validate package signatures from a stream


Pass the original PPTX/PPTM package stream and an explicit security provider.
The managed provider is available in the optional `OfficeIMO.Security` package:

```csharp
using System.IO;
using OfficeIMO.PowerPoint;
using OfficeIMO.Security;

static OfficePackageSignatureValidationReport ValidateUpload(Stream upload) =>
    PowerPointDocument.ValidateSignatures(upload, OfficeSecurityProvider.Default);
```

The stream stays open on success and failure. Seekable streams are read from the
beginning and their original position is restored; non-seekable streams are read
from the current position. The existing validation options control certificate
policy and package limits, including the maximum bytes buffered from the stream.

## Before sharing


```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

using var presentation = PowerPointDocument.Load("Pitch.pptx");
OfficeHiddenDataReport report = presentation.RemoveHiddenData();
foreach (OfficeHiddenDataFinding finding in report.Findings) Console.WriteLine($"{finding.Outcome} {finding.Kind} at {finding.Location}");
presentation.Save("Pitch-shared.pptx");
```

`RemoveHiddenData()` removes properties, comments, speaker notes, custom XML, image metadata and the thumbnail, and reports each item. Hidden slides, hidden shapes and off-slide shapes are removed only when `OfficeHiddenDataKinds.HiddenContent` is selected. Comments you keep can have their authors anonymized. Provenance, such as Content Credentials and an image's AI-generated declaration, is reported and kept unless `OfficeHiddenDataKinds.Provenance` is selected; `PowerPointDocument.RemoveProvenance(inputPath, outputPath)` removes only provenance from a file. See the [hidden data matrix](../Docs/officeimo.hidden-data-support-matrix.md).

## Inspection without export payloads

`PowerPointExtractOptions.IncludeMarkdown = false` makes `ExtractMarkdownChunks`
emit plain slide/table/note text without constructing Markdown. Extraction options
are snapshotted when the enumerable is created. `PowerPointLoadOptions.AllowLegacyProjection = false`
rejects binary PPT before secondary payload/model projection, including encrypted
legacy input; ordinary loads keep the default import behavior.

`InspectEmbeddedPayloads(options, cancellationToken)` inventories inert package,
OLE and ActiveX descriptors and provides selected bounded `OpenRead(ordinal)`
streams. `OpenEmbeddedPayload(id, maxBytes, cancellationToken)` opens one
payload directly. Keep the presentation open while requesting reads; returned
complete read-only streams are caller-owned and survive presentation disposal.
The [Core payload contract](officeimo.core-guide.md#bounded-embedded-payload-reads)
defines count, member, aggregate and cumulative work limits, unknown lengths and
optional hashing. `InspectVbaProjectMetadata()` inventories the part and signature
relationship without reading binary module content, with
`ModuleInspectionRequested = false`.

If OfficeIMO saves you time, please consider supporting the work through [GitHub Sponsors](https://github.com/sponsors/PrzemyslawKlys) or [PayPal](https://paypal.me/PrzemyslawKlys). PowerShell users should use [PSWriteOffice](https://github.com/EvotecIT/PSWriteOffice) for the PowerShell-facing experience.

## Loading and legacy files

For a deck from an untrusted source, use the bounded load profile:

```csharp
using var incoming = PowerPointDocument.Load("upload.pptx", PowerPointLoadOptions.UntrustedDefaults);
```

It rejects macros, embedded payloads, ActiveX, and external relationships before parsing. Ordinary load options retain compatibility with decks containing those parts; set `PackageSecurity` explicitly for another policy. Without it, a load refuses only a package that unpacks to more than 1 GiB and more than 200 times its size.

Retain a structural report of the exact input used by the loader:

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

using var presentation = PowerPointDocument.Load("review.pptx", new PowerPointLoadOptions {
    AccessMode = OfficeDocumentAccessMode.ReadOnly,
    PackageSecurity = new OfficePackageSecurityOptions { MaxPackageBytes = 64L * 1024 * 1024 },
    CaptureSourcePackageSecurity = true
});
Console.WriteLine(presentation.SourcePackageSecurityReport?.ContainerKind);
Console.WriteLine(presentation.SourcePackageSecurityScope);
var loadedSafety = presentation.InspectContentSafety();
```

The captured package report stays attached to the original source scope when the
model is later edited. Loaded-content safety inspection examines that current model
without reopening, saving or running presentation content. Capture is opt-in;
native import and package limits remain necessary. A macro or signature part is
an inert descriptor, not execution or cryptographic-validation evidence.

Load operations are detached from their source. Persistence is explicit by default, and read-only intent or
save-on-dispose behavior uses the same shared lifecycle options as Word and Excel:

```csharp
using var edited = PowerPointDocument.Load("deck.pptx");
edited.ReplaceAll("Draft", "Approved");
edited.Save();

using var inspected = PowerPointDocument.Load("deck.pptx",
    new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });

using var output = new MemoryStream();
using var streamed = PowerPointDocument.Create(output);
streamed.AddSlide().AddTitle("Stream-backed deck");
streamed.Save();
```

### PowerPoint 97-2003 binary files

Normal loading detects the OLE document streams, so callers do not need a separate code path for `.ppt`,
`.pot`, or `.pps` input. Supported binary content is projected into the same editable model used for PPTX:

```csharp
using var presentation = PowerPointDocument.Load("legacy-deck.ppt");

Console.WriteLine(presentation.SourceFormat); // Ppt
presentation.ReplaceAll("Draft", "Approved");
presentation.SaveCopy("updated.pptx");
```

Set `OnReport` on the load options when an import gate needs parser diagnostics and a conversion-loss result:

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Legacy;

OfficeIMO.OfficeConversionReport report = null!;
using PowerPointDocument presentation = PowerPointDocument.Load("legacy-deck.ppt",
    new PowerPointLoadOptions { OnReport = r => report = r });
foreach (OfficeIMO.OfficeDiagnostic diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

Native binary saving is selected by a `.ppt`, `.pot`, or `.pps` destination, or explicitly through
`ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })`. Fresh binary authoring and supported PPTX conversion use the same
slides, masters, layouts, placeholders, themes, text, shapes, pictures, notes, comments, interactions,
transitions, animations, properties, macros, embedded objects, and media contracts exposed by the normal
PowerPoint model:

Explicit `.pptx` output is macro-free. VBA imported from a binary presentation remains available in the
editable model and is retained when saving back to `.ppt`, `.pot`, or `.pps`. Saving it to `.pptx` would remove the macros, so
`Save("output.pptx")` and `ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx })` are refused until you set
`LossPolicy = OfficeLossPolicy.Report`.
Matching macro-enabled Open XML path destinations (`.pptm`, `.potm`, `.ppsm`, and `.ppam`) preserve their
package type and VBA, including encrypted path saves. Associated no-format stream saves preserve the loaded
macro-enabled package type and VBA as well.

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Legacy;

using var presentation = PowerPointDocument.Create("simple-deck.ppt");
var slide = presentation.AddSlide();
slide.AddTitle("Binary PowerPoint");
slide.AddTextBox("Written without PowerPoint automation.");
slide.AddRectangle(OfficeIMO.OfficeLength.Emus(600000), OfficeIMO.OfficeLength.Emus(3200000), OfficeIMO.OfficeLength.Emus(1800000), OfficeIMO.OfficeLength.Emus(700000));

PptWritePreflightReport report = presentation.AnalyzeLegacyPptWrite();
if (report.CanWrite) {
    presentation.Save();
}
```

Imported binary files use a preservation-aware writer: no-op saves can retain the original compound file,
representable edits append compatible records, and unrelated or unknown records and streams remain intact.
Saving blocks on known loss by default. Tables, charts, and SmartArt can be converted to deterministic static
PNG visuals only after the caller accepts the reported loss with
`new PowerPointSaveOptions { LossPolicy = OfficeLossPolicy.Report }`. Features with no safe
binary representation are blocked rather than silently omitted.

The versioned capability catalog is the source of truth for import, fresh binary authoring, binary round-trip,
and PPTX-to-binary behavior:

```csharp

string json = PptCapabilityCatalog.ToJson();
string markdown = PptCapabilityCatalog.ToMarkdown();
PptCapability pictures = PptCapabilityCatalog.Get(
    PptFeature.RasterPictures);
```

Password-to-open encryption works for both Open XML and binary presentations. Binary destinations use RC4
CryptoAPI for PowerPoint 97-2003 compatibility; it is a legacy interoperability mechanism, not modern
cryptography:

```csharp
using var encrypted = PowerPointDocument.Load(
    "protected.ppt", new PowerPointLoadOptions { Password = "open-password" });

encrypted.Save("protected-copy.ppt",
    new PowerPointSaveOptions {
        Password = "new-password",
        LegacyPptEncryptionKeySizeBits = 128,
        LegacyPptEncryptDocumentProperties = true
    });
```

`InspectSignatures()` detects Open XML and legacy binary signature metadata. The safe default blocks a
mutating save of signed content; callers must explicitly choose through
`PowerPointSaveOptions.SignatureMutationPolicy` whether invalidated signature markup should be removed or
preserved. `SignPackage(...)` and `ValidateSignatures(...)` use an explicitly
supplied `IOfficeSecurityProvider` for OPC creation and cryptographic validation without adding a transitive
`OfficeIMO.Security` dependency.

## What it does

- Creates and edits PowerPoint presentations, slides, slide size, text boxes, pictures, tables, charts, backgrounds, transitions, notes, and metadata.
- Reads and writes `.ppt`, `.pot`, and `.pps` through a dependency-free binary parser, native writer, and preservation-aware incremental writer.
- Keeps generated output as editable PowerPoint content instead of screenshots.
- Reports editable, partially editable, preserved, and unsupported deck features through `InspectFeatures()` before edit-heavy round trips.
- Composes reusable semantic plans through one `presentation.Compose(plan, options)` workflow.
- Composes semantic slides from fourteen theme layouts on a 12-column grid: Title, Section, TitleAndContent, TwoContent, Comparison, Kpi, Cards, Process, Quote, ImageFull, Closing, CaseStudy, Logos and Coverage. Long titles, lists, tables and tile sets continue on balanced slides instead of overflowing.
- Gives new presentations theme text styles, title and body placeholders and native footer and slide-number placeholders, so unformatted text uses the theme fonts and sizes everywhere.
- Inspects deck rhythm before rendering so repetitive layouts, dense streaks, long sections, and missing closings are visible to automation.
- Authors every `OfficeIMO.OfficeChartType` family from one shared chart contract, including categorical combo charts and secondary value axes.
- Authors bounded semantic SmartArt, shared custom geometry, classic and modern threaded comments, custom shows, embedded OLE objects, and opaque VBA projects through the normal presentation model.
- Preserves and reports broader animation timelines while exposing first-party shape, text, and chart animation workflows for supported effects.
- Supports encrypted Open XML and RC4 CryptoAPI binary presentation save/load workflows.
- Uses Open XML directly, making it suitable for services, build agents, desktop apps, and automation hosts.

### Imported charts, SmartArt, timelines, media, and OLE

Imported 3-D bar, line, area, and pie charts, of-pie charts, stock charts, and
surface charts support in-place data updates when their referenced caches and
embedded workbook can be changed consistently. `InspectImportedContent()`
reports the native family and export boundary. Image and PDF export draw these
families as an explicit flat 2-D projection and report what it leaves out
(`chart-flattened` in both PDF and images);
producer-specific storage or chart groups that do not have a safe model remain
preservation-only. Series and slices that store no colour or marker take the
colours and markers PowerPoint gives them, from the chart's classic style
number and the theme.

Image and PDF export draw SmartArt from the shapes PowerPoint caches with the
diagram, so producer layouts keep their geometry, colours and text. When that
drawing is missing or no longer matches the diagram text, the diagram is laid
out by the layout definition in the file, with the size of its text. Changing a
label or the size of a diagram does the same. A definition that can't
be followed leaves the cached shapes with the new labels, or export falls back
to the supported semantic layouts. A diagram that fits none of them is left out
of the export and reported.

`PowerPointSmartArt.TryGetTopology(...)` exposes text, sibling order, and parent
connections only when the imported layout can be represented safely.
`UpdateTopology(...)` rejects node creation/deletion, cycles, and connections
that would change the meaning of the supported SmartArt family.

Slides can append motion, rotation, and command timeline actions without
rebuilding an imported timing tree. Actions can be edited or removed by native
timing ID. Linked and embedded audio/video expose playback, trim, fade, target,
and payload controls; linked and embedded OLE objects expose their appropriate
URI or package-payload controls. Unmodeled timing and package content remains in
the source package unless a caller explicitly targets a supported node.

## Runnable samples

```powershell
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --powerpoint
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --modern-powerpoint
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --powerpoint-design-brief
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --powerpoint-deck-plan
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --powerpoint-masters
```

## Examples

The quick start creates one simple slide. These examples show the editable deck features that belong in `OfficeIMO.PowerPoint`.

### Title, content, and bullets

```csharp
var slide = presentation.AddSlide();
slide.AddTitle("Quarterly Review");

slide.AddTextBox("Agenda",
    OfficeIMO.OfficeLength.Centimeters(1.5), OfficeIMO.OfficeLength.Centimeters(2.0),
    OfficeIMO.OfficeLength.Centimeters(8.0), OfficeIMO.OfficeLength.Centimeters(1.0));

var agenda = slide.AddTextBox("Topics",
    OfficeIMO.OfficeLength.Centimeters(1.5), OfficeIMO.OfficeLength.Centimeters(3.0),
    OfficeIMO.OfficeLength.Centimeters(10.0), OfficeIMO.OfficeLength.Centimeters(3.0));
agenda.AddList(new[] { "Intro", "KPIs", "Next steps" });
```

### Text geometry

Font sizes, paragraph spacing, indents and text padding use `OfficeLength`. Units are explicit at the call site; nullable properties remove their local override when set to `null`. Line-spacing multipliers and bullet-size percentages remain dimensionless.

```csharp
var text = slide.AddTextBox("Quarterly review");
text.FontSize = OfficeIMO.OfficeLength.Points(18.5);
text.TextMargins(OfficeIMO.OfficeLength.Centimeters(0.3), OfficeIMO.OfficeLength.Points(4),
    OfficeIMO.OfficeLength.Centimeters(0.3), OfficeIMO.OfficeLength.Points(4));
text.ApplyParagraphStyle(new PowerPointParagraphStyle(
    hangingIndent: OfficeIMO.OfficeLength.Points(18),
    spacingAfter: OfficeIMO.OfficeLength.Points(6), lineSpacing: OfficeLineSpacing.Multiple(1.15)));
text.Paragraphs[0].Runs[0].CharacterSpacing = OfficeIMO.OfficeLength.Points(0.25);
```

DrawingML font sizes retain hundredth-point precision and accept 1–4000 points. Absolute paragraph spacing rounds to hundredths of a point using the paragraph conversion rules; character spacing and font sizes use their existing midpoint-away-from-zero conversion. Insets and indentation retain native EMUs.

### Custom paragraph tab stops

`SetTabStops` replaces up to 32 explicit stops and `TabStops` reads them back. Positions use `OfficeLength`; alignment can be left, center, right, or decimal. Passing an empty sequence removes local stops while leaving inherited defaults unchanged. Binary PowerPoint rulers with more stops retain all source entries; their editable projection uses the first 32 and reports the approximation.

```csharp
var paragraph = slide.AddTextBox("Label\t12.50").Paragraphs[0];
paragraph.TabStops(new[] {
    new PowerPointTabStop(global::OfficeIMO.OfficeLength.Points(72), OfficeTabAlignment.Decimal)
});
```

### Images and SVGs

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

slide.AddImage("logo.png",
    OfficeIMO.OfficeLength.Centimeters(23), OfficeIMO.OfficeLength.Centimeters(1.2),
    OfficeIMO.OfficeLength.Centimeters(5), OfficeIMO.OfficeLength.Centimeters(2));

using var logo = File.OpenRead("logo.png");
slide.AddImage(logo,
    OfficeIMO.OfficeLength.Centimeters(2), OfficeIMO.OfficeLength.Centimeters(2),
    OfficeIMO.OfficeLength.Centimeters(5), OfficeIMO.OfficeLength.Centimeters(2));

slide.AddImage("diagram.svg",
    OfficeIMO.OfficeLength.Centimeters(2), OfficeIMO.OfficeLength.Centimeters(5),
    OfficeIMO.OfficeLength.Centimeters(8), OfficeIMO.OfficeLength.Centimeters(4));
```

### Shapes and layout

Shape, SmartArt, audio, video, and OLE placement uses `OfficeLength`. Mix units in
one call as needed. For optional bounds, omitting a value or passing `null` keeps
that method's default position or size; an explicit zero remains zero.

```csharp
slide.AddRectangle(
        OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(1),
        OfficeIMO.OfficeLength.Centimeters(3), OfficeIMO.OfficeLength.Centimeters(1))
    .Fill(OfficeColor.Parse("#E7F7FF"))
    .Stroke(OfficeColor.Parse("#007ACC"));

slide.AddLine(
        OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(3),
        OfficeIMO.OfficeLength.Centimeters(8), OfficeIMO.OfficeLength.Centimeters(3))
    .Stroke(OfficeColor.Parse("#404040"));
```

### Slide masters and layouts

`SlideMasters` lists the masters; each `PowerPointSlideMaster` lists its `Layouts`. Masters and layouts share one
editing surface: `AddShape`, `AddTextBox`, `AddImage`, `AddPlaceholder`, `BackgroundColor`, `SetBackgroundImage`,
`Shapes` and `Placeholders`. Content on a master shows on every slide; content on a layout shows on the slides that
use it. A slide placeholder without its own position follows the layout placeholder, so moving the layout's
placeholder moves it on every slide.

```csharp
PowerPointSlideMaster master = deck.SlideMasters[0];
master.AddImage("logo.png", new OfficeRect(OfficeLength.Centimeters(29), OfficeLength.Centimeters(17.5),
    OfficeLength.Centimeters(4), OfficeLength.Centimeters(1.2)));

PowerPointSlideLayout layout = master.AddLayout("Picture and content");
layout.AddPlaceholder(PowerPointPlaceholderType.Title, new OfficeRect(
    OfficeLength.Centimeters(1.5), OfficeLength.Centimeters(1), OfficeLength.Centimeters(31), OfficeLength.Centimeters(2)));
layout.AddPlaceholder(PowerPointPlaceholderType.Picture, new OfficeRect(
    OfficeLength.Centimeters(1.5), OfficeLength.Centimeters(3.5), OfficeLength.Centimeters(12), OfficeLength.Centimeters(13)));

PowerPointSlide slide = deck.AddSlide(layout);
slide.AddTextBox("Quarterly review").BindToPlaceholder(PowerPointPlaceholderType.Title);
slide.AddImage("team.jpg").BindToPlaceholder(PowerPointPlaceholderType.Picture);
```

`BindToPlaceholder` puts a text box, picture, table or chart into a layout placeholder the way PowerPoint does: the
shape keeps the placeholder binding and replaces an empty slide instance of it. A text box inherits the placeholder's
geometry and text formatting; a picture is cropped to fill the placeholder; a table spans its width and keeps its
row heights.

`AddLayout` adds an empty custom layout; `Duplicate` copies a layout (or a whole master with its theme) and
`AddSlideMaster` adds a master with the default theme and standard layouts. `Remove()` refuses a layout that slides
still use; `Remove(replacement)` moves those slides to another layout first. A master keeps at least one layout and
a presentation at least one master. `slide.Layout` and `slide.Layout(layout)` read and change a slide's layout.

### Connectors

`AddConnector` adds a straight, elbow or curved connector glued to two shapes. Pass connection-site indexes, or let
OfficeIMO pick the closest pair of sites that face each other. `ConnectionSites` lists a shape's sites (index,
position and outgoing direction) from its preset geometry: rectangles, rounded rectangles, diamonds, ellipses,
triangles, common flowchart shapes, pictures, tables and charts, and custom geometry whose sites use literal
coordinates. Moving, resizing, rotating or flipping a glued shape through the API reroutes its connectors; call
`Reroute()` after editing geometry another way.

```csharp
PowerPointAutoShape draft = slide.AddRectangle(OfficeLength.Centimeters(2), OfficeLength.Centimeters(6),
    OfficeLength.Centimeters(5), OfficeLength.Centimeters(2));
PowerPointAutoShape done = slide.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Centimeters(14),
    OfficeLength.Centimeters(10), OfficeLength.Centimeters(5), OfficeLength.Centimeters(2.5));

PowerPointConnector arrow = slide.AddConnector(draft, done, new PowerPointConnectorOptions {
    Kind = OfficeConnectorKind.Elbow, StartSite = 3, EndSite = 0,
    StrokeColor = OfficeColor.Parse("1F4E79"), StrokeWidth = OfficeLength.Points(2),
    StrokeDashStyle = OfficeStrokeDashStyle.Dash, EndArrow = OfficeLineMarkerKind.Triangle
});

done.MoveBy(OfficeLength.Centimeters(1), OfficeLength.Zero); // the connector follows
```

Connectors glue to top-level shapes on the same slide. Rerouting draws one or two bends for elbow and curved
connectors; it does not avoid obstacles.

### Tables from data

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

var rows = new[] {
    new SalesRow("Alpha", 12, 15),
    new SalesRow("Beta", 9, 11)
};

var columns = new[] {
    PowerPointTableColumn<SalesRow>.Create("Product", row => row.Product).Width(OfficeIMO.OfficeLength.Centimeters(4.0)),
    PowerPointTableColumn<SalesRow>.Create("Q1", row => row.Q1),
    PowerPointTableColumn<SalesRow>.Create("Q2", row => row.Q2)
};

slide.AddTable(rows, columns, new PowerPointTableOptions {
    Left = OfficeIMO.OfficeLength.Centimeters(1.5),
    Top = OfficeIMO.OfficeLength.Centimeters(4),
    Width = OfficeIMO.OfficeLength.Centimeters(20),
    Height = OfficeIMO.OfficeLength.Centimeters(6),
    Style = "Medium Style 2 - Accent 1"
});

record SalesRow(string Product, int Q1, int Q2);
```

Table rows and columns use `OfficeLength`: `table.Columns[index].Width` and `table.Rows[index].Height` read and change each size; convert them with `ToPoints()` or `ToCentimeters()` when a numeric value is needed. `cell.RowSpan` and `cell.ColumnSpan` report merged cells, and `table.MergeCells(...)` merges a range.

Use `slide.BackgroundColor` for a solid slide background or `slide.BackgroundNoFill()` for an explicit no-fill override that suppresses inherited layout or master fills. No-fill survives save/reopen and is returned as `PowerPointSlideBackgroundKind.None` by `GetBackground()`.

Set `table.GetCell(row, column).FillColor` to an RGB hex color to replace the cell's local fill. Set `NoFill = true` to show the slide background through that cell and suppress table-theme shading. Setting `NoFill = false` removes that override; setting `FillColor = null` removes only a local solid fill. Cell indexes are zero-based. Explicit no-fill survives PPTX save/reopen, image export and native PPT conversion.

Use `cell.Borders(PowerPointTableCellBorders.Bottom, "FF0000", 3)` to set selected edges while preserving the others. Widths are in points and must fit DrawingML's 0–1584-point range. `cell.HideBorders(...)` explicitly hides selected edges and overrides table styling; `cell.ClearBorders(...)` removes local edge declarations so they can inherit the table style. Setting a solid border after hiding it replaces the no-fill declaration.

### Charts from data

New charts take their typography, gridlines, spacing and automatic series colours
from the presentation's theme. Modern line charts show markers only for fewer
than three points; Classic uses circles. Explicit marker choices and point
styling take precedence, and data-only updates preserve native marker formatting.
Clearing axis-label text styling restores the theme defaults and retains rotation.

```csharp
using OfficeIMO.PowerPoint;
using OfficeIMO;
using OfficeIMO.Drawing;

var metrics = new[] {
    new MetricRow("Q1", 120, 32),
    new MetricRow("Q2", 145, 36),
    new MetricRow("Q3", 172, 41),
    new MetricRow("Q4", 190, 44)
};

var chartData = new OfficeChartData(
    metrics.Select(row => row.Quarter),
    new[] {
        new OfficeSeries("Revenue", metrics.Select(row => row.Revenue)),
        new OfficeSeries("Margin", metrics.Select(row => row.Margin))
    });

var slide = presentation.AddSlide();
slide.AddTitle("Revenue and margin");

slide.AddChart(OfficeChartType.ColumnClustered, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = OfficeIMO.OfficeLength.Centimeters(1.4), Top = OfficeIMO.OfficeLength.Centimeters(3.0), Width = OfficeIMO.OfficeLength.Centimeters(13.2), Height = OfficeIMO.OfficeLength.Centimeters(8.0) })
    .Title("Quarterly performance")
    .CategoryAxisTitle("Quarter")
    .ValueAxisTitle("Value")
    .Legend(OfficeChartLegendPosition.Bottom)
    .ChartAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("D9E2F3"))
    .PlotAreaStyle(fillColor: OfficeColor.Parse("F8FAFC"), lineColor: OfficeColor.Parse("D9E2F3"));

record MetricRow(string Quarter, double Revenue, double Margin);
```

### Shared chart families, combo axes, and accessibility

Use `OfficeChartData` when the same categories and series should drive PowerPoint, Excel, Drawing, HTML, PDF,
or image workflows. A series can choose its own chart kind and primary or secondary value axis without a
PowerPoint-only chart model.

`OfficeSeries.PointColors` assigns solid colours by point index. Native chart snapshots preserve
these overrides, including sparse and theme-based fills, so saved and reopened pie, doughnut, and column
charts retain their colours in managed image and PDF exports. A null entry inherits the chart's normal
colour selection. The [image export capability matrix](../Docs/officeimo.image-export-capability-matrix.md#powerpoint)
tracks the exact chart appearance boundary.
PDF export uses the native chart style unless `PowerPointPdfExportOptions.ChartRendering.Style` supplies an override.

Charts made by PowerPoint, Excel or Word draw with their default formatting, including round line caps,
series and point data labels, error bars, trendlines with their forecasts and legend entries, best-fit pie labels
with leader lines, and number formats as spreadsheet cells show them; an invalid number format is drawn as General
with a `chart-approximation` warning. Other formatting the
renderer cannot draw exactly makes `ToImage` and PDF export skip the chart with `unsupported-chart`. Set
`ChartRendering.Fidelity = OfficeChartFidelity.BestEffort` on `PowerPointImageExportOptions` or `PowerPointPdfExportOptions`
to draw the closest approximation instead; each approximation is reported as a `chart-approximation` warning, so a
caller can still reject the result:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

OfficeImageExportResult preview = presentation.Slides[0].ToImage(new PowerPointImageExportOptions {
    ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort }
});
bool approximated = preview.Diagnostics.Any(diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
```

```csharp
using OfficeIMO.PowerPoint;
using OfficeIMO;
using OfficeIMO.Drawing;

var sharedData = new OfficeChartData(
    new[] { "Q1", "Q2", "Q3", "Q4" },
    new[] {
        new OfficeSeries("Revenue", new[] { 120d, 145d, 172d, 190d }) {
            Color = OfficeColor.Parse("#0B7FAB"),
            ShowMarkers = false,
            ChartType = OfficeChartType.ColumnClustered
        },
        new OfficeSeries("Margin", new[] { 22d, 26d, 31d, 35d }) {
            Color = OfficeColor.Parse("#E85D04"),
            ShowMarkers = true,
            MarkerSize = OfficeLength.Points(8),
            ChartType = OfficeChartType.Line,
            AxisGroup = OfficeChartAxisGroup.Secondary
        }
    });

PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, sharedData, new OfficeIMO.PowerPoint.PowerPointChartOptions {
    Left = OfficeIMO.OfficeLength.Centimeters(1.5), Top = OfficeIMO.OfficeLength.Centimeters(3),
    Width = OfficeIMO.OfficeLength.Centimeters(22), Height = OfficeIMO.OfficeLength.Centimeters(9),
    AltText = "Revenue columns with margin line on a secondary axis",
    IncludeDataSummary = true
});

File.WriteAllText("quarterly-chart.txt", chart.CreateDataSummary());
```

Use `chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 40,
majorUnit: 10, numberFormat: "0").WithTitle("Margin"))` to give the secondary value axis an independent linear
scale. Native data updates preserve these settings, and snapshots carry its bounds, tick units,
tick appearance, number format, and title separately from the primary axis. Use the optional
`majorTickMark` and `minorTickMark` settings for independent inside, outside, or crossing ticks.
Static snapshots reject secondary logarithmic or reversed scales, display units, and explicit
numeric crossing values. Native data updates preserve these settings.

The shared authoring overload covers clustered, stacked, and 100% stacked column/bar; line variants; area
variants; scatter; radar; pie; and doughnut. `TryGetOfficeSnapshot()` returns the same dependency-free contract
used by PNG/SVG, HTML, and PDF paths.

Category and scatter readback retains supported marker shape, size and outline,
connecting-line visibility, and stroke width and dash. Group marker settings and
scatter styles apply when a series does not override them. Static projections
reject unqualified dashes, curved lines, distinct marker and line colours, and
unfilled marker treatments. Native data editing remains available. Cached chart
projections are bounded to 100,000 positions across all native layers.
Point overrides retain their separate 100,000-record limit, including stale and
duplicate records. Native series retain their plotting order, including combination
layers. Gradients, custom or compound outlines, and per-point marker overrides reject
static projection. Supported filled-series outlines are inherited by points, with
explicit point outlines taking precedence. Picture markers reject static projection. Radar series inherit
visible markers only from the native marker style unless the series supplies a marker.

Category discovery checks all populated series before generating fallback labels.
The longest available category cache supplies labels, and shorter series retain
their positions with zero padding. Mixed snapshots require matching category
caches and share one budget for native and normalized positions across the plot.
Marker-only plots use the marker fill; a marker fill cannot replace an unresolved
connecting-line colour in a static export.

Data updates retain cached formula-linked chart and axis titles and custom
labels as native rich text, and custom error bars as numeric literals when
replacing the embedded worksheet. Uncached bindings and unqualified workbook-linked
extensions reject the update before changing chart data or workbook bytes.
Externally linked or unresolved workbook references reject shared and legacy
updates. Compatible repeated layers retain separate native formatting when
they share an axis pair; repeated layers of the same family and axis group
with different axis pairs reject shared replacement.
Legacy category-only updates require a single native chart layer; use shared
`OfficeChartData` for supported combinations. For shared scatter and bubble
authoring, each series' `ChartType` must match the chart kind or be omitted.

```csharp
var mix = new OfficeChartData(
    new[] { "Services", "Licenses", "Support" },
    new[] { new OfficeSeries("Share", new[] { 55d, 30d, 15d }) });

slide.AddChart(OfficeChartType.Doughnut, mix, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = OfficeIMO.OfficeLength.Centimeters(15.2), Top = OfficeIMO.OfficeLength.Centimeters(3.0), Width = OfficeIMO.OfficeLength.Centimeters(8.0), Height = OfficeIMO.OfficeLength.Centimeters(8.0) })
    .Title("Revenue mix")
    .Legend(OfficeChartLegendPosition.Right);
```

### Individual chart point styles

Attach `OfficeSeries.PointStyles` when authoring shared chart data, or call
`chart.SetDataPointStyle(seriesIndex, pointIndex, style)` to edit an existing native chart.
Styles support solid fill, explicit no-fill, outlines, and seven hatch patterns from
`OfficeIMO.OfficeChartHatchPattern`. A null style clears the point's fill and outline
overrides. Values remain unchanged and the chart remains editable in PowerPoint.

Supported point appearances survive save/reopen, shared data updates, snapshots, image and
PDF export, and PowerPoint semantic HTML round trips. Static pie and doughnut legends use
the same colours and styles as the slices. Per-point area styling is retained in native
files but static export reports an approximation and uses the series fill.
See the [shared point-style example](officeimo.core-guide.md#style-individual-chart-points)
for an outlined unknown-status slice and a hatched slice.

### Pie and doughnut geometry

Use `chart.RadialLayout(new OfficeChartRadialLayout(90, 70))` on an existing native
two-dimensional pie or doughnut chart. The first argument rotates the first slice boundary
clockwise from the top (0–360 degrees); the second sets the doughnut hole percentage (10–90).
`chart.RadialLayout` reads the native settings. Save/reopen, data updates, snapshots,
managed image/PDF exports, and semantic HTML round trips preserve them.

### Table and chart together

```csharp
var segments = new[] {
    new SegmentRow("Enterprise", 18, 22, 29, 35),
    new SegmentRow("SMB", 12, 14, 18, 21),
    new SegmentRow("Public", 9, 11, 12, 16)
};

var dashboard = presentation.AddSlide();
dashboard.AddTitle("Segment dashboard");

dashboard.AddTable(segments, new[] {
        PowerPointTableColumn<SegmentRow>.Create("Segment", row => row.Segment).Width(OfficeIMO.OfficeLength.Centimeters(4.0)),
        PowerPointTableColumn<SegmentRow>.Create("Q1", row => row.Q1),
        PowerPointTableColumn<SegmentRow>.Create("Q2", row => row.Q2),
        PowerPointTableColumn<SegmentRow>.Create("Q3", row => row.Q3),
        PowerPointTableColumn<SegmentRow>.Create("Q4", row => row.Q4)
    },
    new PowerPointTableOptions {
        Left = OfficeLength.Centimeters(1.4), Top = OfficeLength.Centimeters(3.0),
        Width = OfficeLength.Centimeters(10.0), Height = OfficeLength.Centimeters(5.0)
    });

var segmentChart = new OfficeChartData(
    segments.Select(row => row.Segment),
    new[] {
        new OfficeSeries("Q1", segments.Select(row => (double)row.Q1)),
        new OfficeSeries("Q2", segments.Select(row => (double)row.Q2)),
        new OfficeSeries("Q3", segments.Select(row => (double)row.Q3)),
        new OfficeSeries("Q4", segments.Select(row => (double)row.Q4))
    });

dashboard.AddChart(OfficeChartType.Line, segmentChart, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = OfficeIMO.OfficeLength.Centimeters(12.2), Top = OfficeIMO.OfficeLength.Centimeters(3.0), Width = OfficeIMO.OfficeLength.Centimeters(12.0), Height = OfficeIMO.OfficeLength.Centimeters(6.5) })
    .Title("Segment trend")
    .Legend(OfficeChartLegendPosition.Bottom);

record SegmentRow(string Segment, int Q1, int Q2, int Q3, int Q4);
```

### Slides, notes, and duplication

```csharp
var duplicate = presentation.DuplicateSlide(0);
duplicate.Hidden = true;
duplicate.Notes.Text = "Backup slide for Q&A.";
```

### Feature inspection

Use `InspectFeatures()` before broad edits or automated round trips when input decks may contain package features outside the editable OfficeIMO surface:

```csharp
using var presentation = PowerPointDocument.Load("incoming.pptx");

PowerPointFeatureReport report = presentation.InspectFeatures();
report.EnsureNoUnsupportedFeatures();

foreach (PowerPointFeatureFinding feature in report.PreservedFeatures) {
    Console.WriteLine($"{feature.Name}: {feature.Count}");
}
```

### Accessibility, review, and animation inspection

Generated and imported decks can be inspected with structured policies before they enter CI or a publishing workflow:

```csharp
using var presentation = PowerPointDocument.Load("incoming.pptx",
    new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });

var options = new PowerPointInspectionOptions {
    InspectFeatures = true,
    InspectReviewComments = true,
    InspectAnimations = true,
    Accessibility = PowerPointAccessibilityOptions.ForProfile(OfficeAccessibilityPolicyProfile.Strict)
};
PowerPointInspectionReport inspection = presentation.Inspect(options);
inspection.Accessibility!.SaveJson("incoming.accessibility.json");
inspection.Accessibility.EnsureCompliant();
Console.WriteLine($"{inspection.ReviewComments!.Comments.Count} comments, " +
                  $"{inspection.Animations!.Nodes.Count} timing nodes");
```

`InspectAccessibility()` returns the same `OfficeAccessibilityReport` as the Word checker. Each `OfficeAccessibilityFinding` has a `Location` such as `Slide 3`, the zero-based slide in `LocationIndex`, and the shape's `ObjectId` and `ObjectName`. `InspectReadingOrder()` lists each slide's detected title and its shapes in reading order with their accessibility metadata.

Shapes expose `AltTextTitle`, `AltText`, `Decorative`, `ReadingOrder`, `MoveToReadingOrder(...)`, and language helpers. Designer slides apply accessible defaults. The default report treats missing alternative text, table headers, slide titles, and resolvable contrast failures as errors; the strict profile also requires explicit document and shape metadata.

Saving a signed package is blocked by default because mutation invalidates existing signatures. Set `PowerPointSaveOptions.SignatureMutationPolicy` to `RemoveInvalidatedSignatures` or `PreserveSignatureMarkup` explicitly only after inspecting `InspectSignatures()`.

### Review threads, custom shows, and VBA projects

Classic comments round-trip through supported PPTX and binary PPT workflows. Modern comments remain an Open XML feature and support replies, status changes, reassignment, and removal. Adding a modern comment writes its explicit slide reference; removing the last comment removes that reference while preserving other slide extensions:

```csharp
var reviewer = new PowerPointCommentAuthor("A. Reviewer", "AR", "reviewer@example.test");
PowerPointModernComment comment = slide.AddComment("Verify the release numbers.", reviewer);
comment.AddReply(reviewer, "Verified against the source report.");

presentation.AddCustomShow("Executive review", new[] { titleSlide, summarySlide });
```

`GetVbaProjectBytes()`, `SetVbaProject(byte[], ...)`, and `RemoveVbaProject()` handle
validated, bounded compound-storage content. `GetVbaProject()` and the typed
`SetVbaProject(OfficeVbaProject, ...)` overload use the
[shared native VBA source model](officeimo.core-guide.md#native-vba-projects):

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;

var project = OfficeVbaProject.Create("Automation");
project.AddModule("Helpers",
    "Public Function Value() As Long\r\nValue = 42\r\nEnd Function\r\n");
presentation.VbaProject(project);
```

Existing projects can be read, edited, and applied through the same model.
Document modules bound to Word or Excel are rejected before the project part changes.
Changed signed projects require explicit
`OfficeVbaEditOptions.RemoveSignatures`; unchanged bytes retain signatures.
Save macro content only to matching macro-enabled Open XML package formats such
as `.pptm`, `.potm`, or `.ppsm`. Source editing adds no runtime dependency and
does not execute VBA or edit binary `.ppt` carriers.

`OfficeDocument.Inspect(path, options).VbaSignatures` reports legacy, agile, and V3 profile evidence for `.pptm`, `.potm`, `.ppsm`, and `.ppam`. `ValidateVbaSignatures(...)` adds managed content binding plus provider-backed CMS, certificate, revocation, and timestamp evidence. `SignVbaProject(...)` clears and recreates the three Microsoft profiles atomically on every supported platform. A registered Microsoft Office SIP is an optional Windows differential check. Apply VBA signatures before an OPC package signature.

### SmartArt and visual proof

Use the bounded semantic SmartArt workflows when native editable diagram data is more useful than flattened artwork:

```csharp
PowerPointSmartArt process = slide.AddSmartArt(
    OfficeDiagramKind.Relationship,
    new[] { "Discover", "Design", "Deliver" });

PowerPointVisualProofReport proof = presentation.InspectVisuals();
proof.RecordArtifact("deck.pptx",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    File.ReadAllBytes("deck.pptx"));
File.WriteAllText("deck.visual-proof.json", proof.ToJson());
```

The bounded semantic layouts cover process, hierarchy, cycle, list, matrix, pyramid, and relationship diagrams. `AddCustomGeometry(...)` accepts shared `OfficeShape` path or polygon geometry and writes editable DrawingML `custGeom` content.

The visual proof report records structural and extraction evidence, accessibility results, shared-snapshot diagnostics, PNG/SVG hashes, caller-supplied conversion artifacts, and perceptual-comparison results. PowerPoint Desktop reference rendering lives in the opt-in development verification sources under `Build/Verification/PowerPoint`. The PowerPoint tests and ChartForgeX delivery example reuse that source; shipped generation and export use managed OfficeIMO APIs without Office automation. Attach externally rendered evidence to the same report with `RecordArtifact(...)` and `RecordPerceptualComparison(...)`.

`SetGridSpacing` and guide creation use explicit `OfficeLength` values.
`AddGuide` returns its `PowerPointGuideInfo`; `AddColumnGuides` and `AddRowGuides`
return the guide values they created. The guide position is available as `Position`.

### Designer composition

Use a semantic plan when a deck needs readable business composition without hand-positioning every object.
`PowerPointDeckPlan` owns intent and `PowerPointDocument.Compose(...)` is the only public rendering operation:

Inside custom composition callbacks, `AddTitle`, `AddCardGrid`,
`AddCalloutBand` and the other composite Add methods return the shapes they
create. Each shape remains attached and editable through the object model.

```csharp
using var presentation = PowerPointDocument.Create("proposal.pptx");

var brief = PowerPointDesignBrief
    .FromBrand(OfficeColor.Parse("#008C95"), "client-demo", "technical rollout proposal")
    .Identity("Client Theme", footerLeft: "CLIENT", footerRight: "Service deck");

var plan = new PowerPointDeckPlan()
    .AddSection("Delivery plan", "Implementation overview")
    .AddProcess("Rollout", "Editable native shapes", new[] {
        new PowerPointProcessStep("Discover", "Confirm scope and dependencies."),
        new PowerPointProcessStep("Deliver", "Implement in controlled waves."),
        new PowerPointProcessStep("Operate", "Hand over evidence and ownership.")
    });

PowerPointCompositionOptions composition = PowerPointCompositionOptions.FromBrief(brief);
composition.SelectBestAlternative = false;
composition.AlternativeIndex = 0;
PowerPointCompositionResult result = presentation.Compose(plan, composition);
presentation.Save();
```

For ordinary content slides, `AddContent` accepts the same typed blocks that the
layout engine renders. `PowerPointLayout.Auto` selects a layout from the content;
an explicit layout such as `Quote`, `Kpi` or `Comparison` requests that composition.

```csharp
var plan = new PowerPointDeckPlan()
    .AddContent("Delivery results", new PowerPointLayoutBlock[] {
        new PowerPointLayoutKpi("96%", "On time", "+4 points"),
        new PowerPointLayoutKpi("42", "Deliveries")
    })
    .Add(new PowerPointContentPlanSlide("What changed", new PowerPointLayoutBlock[] {
        new PowerPointLayoutQuote("Clear evidence makes decisions easier.", "Review team")
    }, PowerPointLayout.Quote) { Notes = "Discuss the evidence before the decision." });

var result = presentation.Compose(plan, composition);
presentation.Save();
```

Blocks cover paragraphs, nested lists, tables, charts, images, columns, quotes,
metrics, cards, process steps and locations. Speaker notes stay out of the visible
body. Long content continues through the shared layout engine, and `result.Slides`
contains every physical slide, including those continuations. An incompatible
explicit layout falls back automatically and reports a preflight warning.
Automatic selection uses the logical plan position for both previews and rendering;
physical continuations do not turn a short plan into a longer story.

Cards reduce grid density before shrinking headings below 16pt or body text below
12pt. An oversized card continues at measured body-line and bullet boundaries,
repeating its heading and logical card number. An unbreakable word or heading
that cannot fit at the minimum size raises an argument error without appending
partial slides. Custom `PowerPointSlideCompositionContext.AddCardGrid` regions
accept at most six cards and reject content that does not fit before adding any
card shapes; use content slides when automatic continuation is needed.

`PowerPointLayoutKpi.FromDelta` formats a signed change and chooses its arrow.
With the `%` unit, `0.12` means `+12%`. Set `GoodDirection` to `Down` for metrics
such as latency or incident counts, where a decrease is an improvement. The
indicator uses the theme's success or danger color; an explicit `Color` overrides
that choice. `Trend` can supply a direction when change text has no leading sign.

Tables require at least one column heading and matching cell counts in every row.
Set `IncludeHeaders = false` to omit the heading row on every continuation; a
headerless table must contain at least one data row. A column
contains one body block, optionally preceded by a short paragraph, and may have a
heading. Use separate slides for different semantic block kinds; a case study can
combine up to four narrative cards and three metrics. Explicit `OfficeColor` roles
remain native theme references, while literal colours remain literal.

New presentations take their colours, fonts, type scale and slide margins from an `OfficeTheme`
(`PowerPointCreateOptions.Theme`, `OfficeTheme.Modern` by default). Every semantic slide is composed from the
same theme layouts: a shared header with the section title as eyebrow, content on a 12-column grid, and the deck
title and slide number in the footer. A brief or design contributes its brand accent and fonts. The visual
contract is in [`Docs/officeimo.visual-design.md`](../Docs/officeimo.visual-design.md#powerpoint-layouts).

Use a semantic plan when the whole story should stay reusable. Story slides render as native charts, tables,
pictures, shapes, and connectors rather than flattened artwork. Oversized appendix tables continue across slides,
and the rhythm report can be evaluated before the deck is created.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

var chartStory = new PowerPointChartStoryContent(
    OfficeChartType.ColumnClustered,
    new OfficeChartData(
        new[] { "Q1", "Q2", "Q3", "Q4" },
        new[] { new OfficeSeries("Adoption", new[] { 28d, 43d, 61d, 72d }) }),
    new[] { "Adoption improved every quarter." }) {
    Provenance = "Customer success dataset",
    AltText = "Quarterly adoption columns",
    DataSummary = "Adoption rose from 28 to 72 percent."
};

var plan = new PowerPointDeckPlan()
    .AddSection("Quarterly review", "Decision-ready evidence")
    .AddChartStory("Adoption", null, chartStory)
    .AddClosing("Next action", new PowerPointClosingContent(
        "Turn the evidence into action.", "Approve the pilot"));

PowerPointCompositionResult result = presentation.Compose(plan,
    PowerPointCompositionOptions.FromBrief(brief));
PowerPointDeckRhythmReport rhythm = result.Plan.InspectRhythm(result.Design);
```

### Corporate templates and brand import

Inventory a real `.pptx` or `.potx` before generating slides. The inventory exposes masters, named layouts, semantic placeholders, theme tokens, likely logos, footer content, slide size, and layout safe areas. Missing or ambiguous semantic names fail with candidate diagnostics instead of selecting an arbitrary layout.

```csharp
PowerPointTemplateInventory inventory =
    PowerPointTemplate.Inspect("Corporate.potx");

PowerPointTemplateLayoutInfo contentLayout =
    inventory.ResolveLayout("Executive Summary");

var layoutMap = new PowerPointTemplateLayoutMap()
    .Map(PowerPointDeckPlanSlideKind.Section, inventory, "Title")
    .Map(PowerPointDeckPlanSlideKind.Capability, contentLayout);

using var presentation = PowerPointDocument.Create(
    "Proposal.pptx",
    new PowerPointCreateOptions {
        Template = "Corporate.potx",
        TemplateSlides = PowerPointTemplateSlideRetention.None
    });

var plan = new PowerPointDeckPlan()
    .AddSection("Service proposal", "Generated into named corporate layouts.")
    .AddCapability("Operating model", null, new[] {
        new PowerPointCapabilitySection("Governance", "Clear ownership and decisions."),
        new PowerPointCapabilitySection("Delivery", "Repeatable rollout evidence.")
    });

PowerPointDesignBrief brief = inventory.CreateDesignBrief("proposal-seed", "service proposal");
PowerPointCompositionOptions composition = PowerPointCompositionOptions.FromBrief(brief);
composition.TemplateLayouts = layoutMap;
composition.ApplyTheme = false; // the copied template remains the native theme owner
presentation.Compose(plan, composition);
presentation.Save();
```

Use `layout.ResolvePlaceholder("Customer Screenshot")` or `ResolvePlaceholder(PowerPointTemplatePlaceholderRole.Image)` when placing a native image, chart, table, or text box into authored placeholder bounds. `CreateDesignBrief(...)` maps the imported brand into designer tokens; `ApplyBrandTo(...)` applies the same colors and fonts to native theme parts in another presentation.

Concrete `PowerPointDocument`, `PowerPointSlide`, and `PowerPointShape` objects are the editing API. There is
no separate PowerPoint builder vocabulary to learn or keep synchronized.

The concrete `PowerPointDocument`, `PowerPointSlide`, and `PowerPointShape` types shown here are the supported editing surface. Semantic plans remain optional composition input and do not replace the concrete document model.

## PDF export

Forward PDF conversion lives in `OfficeIMO.PowerPoint.Pdf`:

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;

using var presentation = PowerPointDocument.Load("deck.pptx");
presentation.SaveAsPdf("deck.pdf");
OfficeIMO.OfficeConversionReport report = null!;
using var pdf = presentation.ToPdf(new() { OnReport = r => report = r });
byte[] pdfBytes = pdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
```

Installed document fonts are embedded by default. Inspect `report.Diagnostics`
for substitutions, approximations, and omissions. Use `OfficeIMO.Pdf.PowerPoint`
when reconstructing PDF content as editable slides.

## Managed image export

Slides and presentation batches can be exported as PNG, JPEG, TIFF, lossless WebP, or SVG:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

byte[] jpeg = slide.ToImage(new PowerPointImageExportOptions {
    Format = OfficeImageExportFormat.Jpeg,
    RasterEncoding = new OfficeRasterEncodingOptions {
        Jpeg = new OfficeJpegEncodeOptions { Quality = 92 }
    }
}).Bytes;

OfficeConversionReport report = presentation.SaveAsImages("slide-previews",
    new PowerPointImageExportOptions {
        PageSelector = OfficePageSelector.Parse("1-3"),
        Content = PowerPointSlideImageContent.Visible | PowerPointSlideImageContent.HiddenSlides,
        MaxOutputWidth = 1600,
        MaxOutputHeight = 900,
        Format = OfficeImageExportFormat.Webp
    });
```

`OfficeIMO.Drawing` owns sizing and the common raster encoders. `PowerPointImageExportOptions.Content` (`PowerPointSlideImageContent` flags) selects backgrounds, pictures, auto shapes, SmartArt, text boxes, tables, charts, hidden shapes and hidden slides. `PageSelector` selects slides by one-based number. `CreateVisualSnapshot().TextSpans` exposes text geometry.

`ToImage(options)` returns the encoded image as an `OfficeImageExportResult`. Set `OnReport` on the options for fidelity diagnostics. `ToImageAsync(options)` returns an `OfficeConversionResult` with the image in `Value` and the diagnostics in `Report`. `SaveAsImage(pathOrStream, options)` and `SaveAsImages(folder, options)` return `OfficeConversionReport`; `LossPolicy = OfficeLossPolicy.Fail` rejects diagnosed loss before writing. The async save forms support cancellation, and caller-owned streams stay open. `FileConflict` controls existing output files.

## Content provenance

Add the `OfficeIMO` front-door package for the shared inspection entry point.

`OfficeIMO.OfficeDocument.Inspect("input.pptx", new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!` reports C2PA and AI-specific IPTC metadata in the presentation and its supported embedded images. `PowerPointDocument.RemoveProvenance("input.pptx", "clean.pptx")` removes the selected carriers. Signed-package mutation is blocked unless `OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures` is selected explicitly. Optional cryptographic C2PA verification remains in `OfficeIMO.Security`.

When the presentation is already in memory, inspect its encoded package bytes directly. This overload validates the package and inspects supported provenance without accessing the filesystem:

```csharp
using OfficeIMO.PowerPoint;
using OfficeIMO.Provenance;

static OfficeProvenanceReport InspectUploadedPowerPoint(byte[] packageBytes) =>
    OfficeIMO.OfficeDocument.Inspect(new MemoryStream(packageBytes), "upload.pptx",
        new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!;
```

## Concealed-content inspection and cleanup

`OfficeDocument.Inspect(path, new OfficeInspectOptions { ContentSafety = new OfficeContentSafetyOptions() }).ContentSafety` reports hidden slides/shapes/groups, zero or fully off-canvas geometry, tiny/transparent/low-contrast text, notes, classic and modern comments, alternative text, and Unicode evidence. `PowerPointDocument.RemoveSelectedContent(...)` uses the native PPTX/PPTM or legacy PPT writer and reinspects the output. Existing signature mutation is blocked unless an explicit supported policy is selected.

## Hyperlink text colors

Assigning `PowerPointTextRun.Color` keeps that explicit color on hyperlinks in readers supporting the native text-color extension. New links without an explicit color use the theme hyperlink color. To use a style-inherited text color, create the link and set `run.HyperlinkUsesTextColor = true`; set it to `false` to select the theme hyperlink color. Clearing `run.Color` preserves this policy, so a link using text color then inherits its color from the surrounding style. The extension is supported by Office 2019 and newer; older readers may ignore it.
