# OfficeIMO.Excel guide

This guide covers the `OfficeIMO.Excel` API beyond the common tasks in the [package README](../Sources/OfficeIMO.Excel/README.md), which also shows installation. Exact coverage and limits are in the [compatibility matrix](../Sources/OfficeIMO.Excel/COMPATIBILITY.md).

## Cells, formulas and formatting

Assigning `null` or `DBNull.Value` through a single cell's `Value(...)` clears its value and formula while keeping its formatting. Use `string.Empty` for an explicit empty string. The batch `SetValues(...)` overloads retain their empty-text behavior.

For ISO date cells (`t="d"`), typed reads keep the written clock time even when the value ends in `Z` or a numeric offset. A time without a date reads as that time on December 30, 1899.

`GetFormattedText()` applies the cell's stored number format; raw and typed reads keep the stored value. Formula calculations retain double precision in numeric caches and use fifteen significant digits when a function converts a number to text. Numeric overflow is cached as `#NUM!`. Calculated text containing XML control characters or isolated surrogate units remains deferred to the spreadsheet application.


```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Budget.xlsx");
ExcelSheet sheet = book.AddSheet("Budget");

sheet.Range("A1:B3").Values(new object?[,] {
    { "Item", "Cost" },
    { "Laptops", 18_500m },
    { "Licenses", 7_250m },
});
sheet.Cell("A4").Value("Total").Bold();
sheet.Cell("B4").Formula("SUM(B2:B3)");

sheet.Range("A1:B1").Bold().FillColor(OfficeColor.Parse("D9EAF7"));
sheet.Range("B2:B4").NumberFormat("#,##0.00");
sheet.Range("B2:B3").ConditionalFormat().DataBar(OfficeColor.Accent1);
sheet.View.Freeze(topRows: 1);
sheet.AutoFitColumns();

book.Save();
```

Rows and columns are 1-based, as in Excel. `sheet.Cell(row, column)` and `sheet.Cell("B4")` return a lightweight
`ExcelCell` handle (a struct, so a loop over cells allocates nothing); `sheet.Range("A1:V1")` returns an
`ExcelRange`. Format a block through its range rather than cell by cell: one range call applies the style under
one lock and saves the stylesheet once. `sheet.UsedRange` returns the range in use, and
`book.GetNamedRange("Total")?.FirstCell` writes through a defined name without parsing its address.

Cells created in a formatted row or column start with that row's or column's style, so values written into a
template keep its number formats and fonts. A date written into a cell that already has a date format keeps it.

Cells are locked by default, and locking only matters once the sheet is protected. Unlock the input cells and
hide the formulas you don't want shown before protecting the sheet:

```csharp
sheet.Range("B2:B3").Locked(false).FillColor(OfficeColor.White, ExcelPatternType.LightGray, OfficeColor.Gray);
sheet.Cell("B4").FormulaHidden();
sheet.Cell("A3").Indent(1);
sheet.Protect();

book.DefineNamedStyle("Input", new ExcelStyleDefinition {
    Locked = false,
    BackgroundColor = OfficeColor.Parse("FFF2CC"),
    BottomBorder = new ExcelBorderLine(ExcelBorderStyle.Thin, OfficeColor.Gray),
});
```

`GetStyle()` reports `Locked`, `FormulaHidden`, `TextIndent` and the fill pattern. `sheet.View.Split(...)` splits
the window into panes that scroll independently, for example
`sheet.View.Split(OfficeLength.Points(150), OfficeLength.Points(60), "D5")`. Excel measures the split from the
window's edges, row and column headings included; `Split()` with no sizes removes it.

Native roles such as `OfficeColor.Accent1` stay linked to the workbook theme.
`Success`, `Warning` and `Danger` use the shared palette selected at creation
or through `book.ApplyTheme(theme)`. Loading a file or replacing raw theme XML
does not infer these status roles, because Excel's native theme has no slots for
them. In that case, pass `color.Resolve(theme)` as a literal color, or call
`book.ApplyTheme(theme)` before authoring with status roles.

## Read rows back as objects


```csharp
using OfficeIMO.Excel;

using var book = ExcelDocument.Load("Orders.xlsx");
foreach (Order order in book["Orders"].RowsAs<Order>()) {
    Console.WriteLine($"{order.Customer}: {order.Total:N0}");
}

record Order(string Customer, string Region, decimal Total, double Margin);
```

Columns map to properties or constructor parameters by header name. `RowsAs` also accepts a factory or an explicit column mapping. For files from outside your organization, load with `ExcelLoadOptions.UntrustedDefaults`. XLSB workbooks are always checked against `OfficePackageSecurityOptions.SecureDefaults` (entry count, sizes, compression ratio, part names) unless `PackageSecurity` sets another policy, and a workbook ZIP whose directory lists more entries than `MaxPartCount` is rejected before it is opened.

For a forward-only read, `OpenReader(pathOrStream, options)` returns an
`ExcelWorkbookDataReader` derived from `DbDataReader`. The shared `OfficeIMO.Data`
mappings also work on loaded documents:

```csharp
using OfficeIMO.Data;
using OfficeIMO.Excel;

using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader("Orders.xlsx",
    new ExcelReaderOptions { SheetName = "Orders" });
List<Order> streamed = reader.RowsAs<Order>().ToList();

using var book = ExcelDocument.Load("Orders.xlsx");
List<Order> loaded = book.RowsAs<Order>(
    options: new ExcelReaderOptions { SheetName = "Orders" }).ToList();
```

Loaded-document `RowsAs` overloads support automatic, configured `RowMapper<T>`
and factory mapping, with `ExcelReaderOptions` and cancellation. Their
`RowsAsParallel` counterparts take `parallelOptions`, format `options`, then
`cancellationToken` and preserve source order. `OpenReaderAsync` returns
`Task<ExcelWorkbookDataReader>` on .NET 8 and later.

Dates stored as text follow `ExcelReaderOptions.DateTimeFormats` for the whole workbook, or a column's own formats.
Listed formats are the whole rule unless `AllowOtherDateTimeFormats` is set; real date cells are not affected.
`ExcelReaderOptions.MappingErrors` collects the cells that `RowsAs` cannot convert instead of stopping at the first one.
It keeps the first 1,000 unless you choose another number, and counts the rest
([details](officeimo.core-guide.md#report-every-bad-cell)).

On .NET 8 and later, XLSX worksheets of 1 MB or more that declare their dimension are checked
while rows are returned, on background threads, so an invalid cell later in the sheet raises
its error from the `Read` that reaches it, after the rows before it. Set
`new ExcelReaderOptions { ValidateWorksheetBeforeFirstRow = true }` to validate the whole worksheet
before the first row instead, where a part-way failure cannot be discarded. Smaller worksheets,
worksheets without a dimension, XLSB and XLS always validate first.

XML Spreadsheet 2003 loads also limit defined names (10,000 by default). Set `ExcelLoadOptions.MaxDefinedNames` for a larger trusted workbook.

## Large exports


The object model keeps the whole workbook editable until `Save()`. For hundreds of thousands of rows, the XLSX and XLSB streaming writers write each row as it arrives with bounded row memory:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

IEnumerable<LogEvent> events = Enumerable.Range(1, 200_000)
    .Select(i => new LogEvent(DateTime.UtcNow.AddSeconds(-i), i % 7 == 0 ? "Warning" : "Info", $"Event {i}"));

using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter("Events.xlsx", new ExcelWriterOptions { CreateTable = true, Theme = OfficeTheme.Modern })) {
    writer.WriteTable("Events", events);
}

record LogEvent(DateTime Time, string Level, string Message);
```

`WriteTable` also takes a `DataTable` or an `IDataReader`, and `WriteTableAsync` takes an `IAsyncEnumerable<T>`. The file is published when the writer is disposed.

The same writer supports binary formats with an explicit format argument. A typed callback writes scalar values directly to native records:

```csharp
using (var writer = ExcelDocument.CreateWriter("Events.xlsb", new ExcelWriterOptions { Format = ExcelFileFormat.Xlsb })) {
    writer.WriteTable("Events", events, new[] { "Time", "Level", "Message" },
        static (row, item) => row.Write(item.Time).Write(item.Level).Write(item.Message));
}
```

Use `ExcelFileFormat.Xls` for BIFF8 output, within its limit of 65,536 rows (including headers) and 256 columns. XLS stages native records in memory, so `RequireStreaming=true` rejects that format. With `SharedStrings=false` (the binary default) text up to 255 characters is written as inline BIFF8 labels; longer text, or `SharedStrings=true`, uses the shared-string table. Binary row writers create plain worksheets and reject tables, AutoFit, freeze panes and declared styles. `row.WriteFormula("=B2*C2")` works in all three formats, and Excel calculates the formulas when the workbook opens. In rows of `BeginTable`, pass `new ExcelCellData(ExcelCellDataKind.Formula, null, "=B2*C2")` as the value. A formula that XLSB or XLS can't store throws `OfficeConversionException`; with `LossPolicy = OfficeLossPolicy.Report` its cell stays blank and the report lists it. Existing `CreateWriter(path)` and `CreateWriter(stream)` calls select XLSX. `WriteData` retains its selector and buffering behavior.

In an editable workbook, `WriteData` with typed columns writes the same plain cells as `(header, selector)` columns, but keeps `int`, `long`, `double`, `DateTime` and `bool` values (and their nullable forms) unboxed until the workbook is saved. `decimal`, `float`, `ulong`, `char` and other values go through the same object path as a selector:

```csharp
sheet.WriteData(events, columns => columns
    .Add("Time", item => item.Time)
    .Add("Level", item => item.Level)
    .Add("Message", item => item.Message));
```

XLS and XLSB numeric cells use IEEE-754 double precision, including when a callback supplies a `decimal`, `long` or `ulong`. Large integers and high-precision decimals may lose digits. Write identifiers or exact decimal text as strings when every digit matters.

## Report sheets


`sheet.Report()` lays out titled sections, KPI rows, paragraphs and tables on a sheet, for workbooks that people read rather than filter:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Summary.xlsx");
book.AddSheet("Summary").Report()
    .Title("Service review", "October")
    .KpiRow([("Availability", "99.95%"), ("Incidents", 3), ("Changes", 41)])
    .Section("Highlights")
    .BulletedList(["No priority 1 incidents", "Patch compliance at 98%"]);
book.Save();
```

## Save as PDF

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;

using var book = ExcelDocument.Load("Orders.xlsx");
OfficeConversionReport report = book.SaveAsPdf("Orders.pdf");
Console.WriteLine($"{report.ItemsWritten} pages, loss: {report.HasLoss}");
```

`SaveAsPdf` comes from [OfficeIMO.Excel.Pdf](../Sources/OfficeIMO.Excel.Pdf/README.md). The report counts the pages written and lists anything the PDF couldn't carry.

## Combine the edits of two people

`MergeChanges` takes the version both people started from and the other changed copy, and returns a new document with the changes of both. The three inputs stay as they are.

```csharp
using var original = ExcelDocument.Load("Plan.xlsx");
using var anna = ExcelDocument.Load("Plan-Anna.xlsx");
using var ben = ExcelDocument.Load("Plan-Ben.xlsx");

try {
    using ExcelDocument merged = anna.MergeChanges(original, ben);
    merged.Save("Plan-Merged.xlsx");
} catch (OfficeMergeConflictException exception) {
    foreach (OfficeMergeConflict conflict in exception.Conflicts)
        Console.WriteLine($"{conflict.Location}: {conflict.Local} or {conflict.Incoming}");
}
```

Cells are compared one by one, with values and formats separately: one person can change the number while the other colours the cell. When one copy inserted, deleted or sorted rows or columns, changes of the other copy to cells that moved are conflicts, because they would land in the wrong place. Pictures and charts that both changed on the same sheet are a conflict too. In PowerShell, use `Merge-OfficeDocumentChange`.

## Chart images


Render each worksheet chart on its own. Scheme colours and series without explicit colours resolve against the workbook theme:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;

using var book = ExcelDocument.Load("Orders.xlsx");
int number = 0;
foreach (ExcelChart chart in book.Sheets.SelectMany(sheet => sheet.Charts)) {
    OfficeImageExportResult png = chart.ToImage(new OfficeChartImageExportOptions { Scale = 2 });
    File.WriteAllBytes($"chart-{++number}.png", png.Bytes);
    foreach (OfficeDiagnostic diagnostic in png.Diagnostics) Console.WriteLine(diagnostic.Message);
}
```

`OfficeChartImageExportOptions` is shared with Word and PowerPoint charts; set `Format`, `Width` and `Height` on it, or leave the size unset to keep the chart's anchor size. Text and lines keep the size they have in Excel, also in images of a range or sheet; for more pixels, raise `Scale` and leave the width and height unset. `SaveAsImage(pathOrStream, options)` writes the image and returns an `OfficeConversionReport`. A chart the shared renderer cannot draw throws `NotSupportedException` with the reason, and `TryGetOfficeSnapshot` checks first without throwing.

## Validate package signatures from a stream


Pass the original XLSX/XLSM package stream and an explicit security provider.
The managed provider is available in the optional `OfficeIMO.Security` package:

```csharp
using System.IO;
using OfficeIMO.Excel;
using OfficeIMO.Security;

static OfficePackageSignatureValidationReport ValidateUpload(Stream upload) =>
    ExcelDocument.ValidateSignatures(upload, OfficeSecurityProvider.Default);
```

The stream stays open on success and failure. Seekable streams are read from the
beginning and their original position is restored; non-seekable streams are read
from the current position. The existing validation options control certificate
policy and package limits, including the maximum bytes buffered from the stream.

## Before sharing


```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var document = ExcelDocument.Load("Budget.xlsx");
OfficeHiddenDataReport report = document.RemoveHiddenData(new OfficeHiddenDataOptions {
    Kinds = OfficeHiddenDataKinds.Default | OfficeHiddenDataKinds.HiddenContent
});
foreach (OfficeHiddenDataFinding finding in report.Findings) Console.WriteLine($"{finding.Outcome} {finding.Kind} at {finding.Location}");
document.Save("Budget-shared.xlsx");
```

`InspectHiddenData()` reports properties, notes, threaded comments and their authors, hidden sheets, rows, columns and names, external links, pivot source paths, custom XML, image metadata and printer settings without changing anything. Hidden content is removed only when selected, because deleting hidden rows or sheets changes formulas that use them. Provenance, such as Content Credentials and an image's AI-generated declaration, is reported and kept unless `OfficeHiddenDataKinds.Provenance` is selected; `ExcelDocument.RemoveProvenance(inputPath, outputPath)` removes only provenance from a file. See the [hidden data matrix](../Docs/officeimo.hidden-data-support-matrix.md).

## Returned authoring objects


`range.ConditionalFormat()` adds rules; each call returns the attached
`ExcelConditionalFormat`, the same editable model used by
`AddConditionalFormattingRule`. Edit the returned model and call
`sheet.UpdateConditionalFormattingRule(rule)` to apply it, or pass it to
`RemoveConditionalFormattingRule` to remove that exact rule. Pivot conditional
formats use the pivot's output range: `sheet.Range(sheet.GetPivotTableRange(name)).ConditionalFormat()`.

`range.AutoFilter()` returns the `ExcelAutoFilter` on that range. `Column(header)` or
`Column(offset)` sets criteria, `Clear()` removes the filter and `Inspect()` reads
current criteria and table ownership. Creating the handle preserves deferred
workbook exports. `AddTableOfContents` returns the sheet it creates, and
`AddPivotManualGrouping` returns the created `ExcelPivotGroupingInfo`.

`CustomProperties` is the shared `OfficeCustomPropertyCollection`: `Set(name, value)`
adds or replaces an `OfficeCustomProperty`, `Remove(name)` deletes one, and the
values are saved with the workbook. Names are case-insensitive.

`AddManualRowPageBreak` and `AddManualColumnPageBreak` return an attached
`ExcelPageBreak` with its worksheet, index, orientation and `Remove()` method.
`SetVbaProjectBytes(bytes or stream)` attaches a `vbaProject.bin` payload and makes the
workbook macro-enabled; `GetVbaProjectBytes()` reads it back and `RemoveVbaProject()` removes it.
`AddIgnoredErrorRegion` returns the created `ExcelIgnoredErrorRegionInfo`.
`AddBackLinksToToc` returns hyperlink metadata keyed by the worksheets receiving
links. Use `AddImage` to create an image and receive its `ExcelImage`.
Image dimensions and anchor offsets use `OfficeLength`: `image.Width`, `image.Height`,
`image.OffsetX` and `image.OffsetY` retain whole EMUs. Two-cell ending offsets use
`ToOffsetX` and `ToOffsetY`. For example, replace `widthPixels: 96` with
`new ExcelImageOptions { Width = OfficeLength.Pixels(96) }`. `Size`, `MoveTo`, `TwoCellEndingMarker` and
`TryGetAbsoluteAnchorBounds` use the same length contract. Cell and ending-marker
offsets on existing XML remain inspectable when signed; `TwoCellEndingMarker`
requires non-negative ending offsets; the absolute-position `AddImage(x, y, ...)` overload requires non-negative
authored positions. HTML round trips preserve signed positions and offsets read
from existing native drawings. Omitted byte-image
sizes remain 96 by 32 pixels at 96 DPI, while file/scaled placement retains its
source-dimension defaults. Remote insertion also uses detected source dimensions
when width, height and scale are omitted; use explicit lengths to request a fixed
96 by 32 pixel image. Raster export applies its pixel rounding and safety
limits when rendering. `GetRangeSize` returns `Width` and `Height` as lengths;
worksheet reports insert images through `sheet.Report().AddImage(...)`.

For a purely decorative picture, set `Decorative = true` on `ExcelImageOptions` and leave `AltText` and
`AltTextTitle` empty. Supplying either description with the decorative flag throws before insertion.


Use `AddImage` with a path, stream or native byte array. `AddImageAsync` reads files
and streams asynchronously or loads an HTTP or HTTPS `Uri`. Geometry, metadata,
network policy and stream ownership belong to `ExcelImageOptions`:

```csharp
ExcelImage logo = sheet.AddImage(2, 3, "logo.png", new ExcelImageOptions {
    ScalePercent = 20,
    AltText = "Company logo",
    AltTextTitle = "Logo"
});
sheet.AddImage("A1:C15", File.ReadAllBytes("header.png"), new ExcelImageOptions {
    Placement = ExcelDrawingPlacement.MoveAndSize
});
await sheet.AddImageAsync(4, 2, new Uri("https://example.org/logo.png"));
```

A single A1 reference uses a one-cell anchor; a colon-delimited range, including
`A1:A1`, uses a two-cell anchor. `AddImage(x, y, source, options)` uses an absolute
anchor. Range anchors determine their own size and reject explicit dimensions or
scale. `LockAspectRatio` sets Excel's picture lock; it does not calculate an omitted
dimension. Streams stay open by default and retain their seekable position;
`LeaveOpen = false` closes them on success, failure or cancellation. Image bytes
are embedded without re-encoding. `Deduplicate = true` shares identical native
payloads within the worksheet drawing while each picture keeps its own metadata;
the default creates separate image parts. `sheet.Report()` uses the same options
and returns the worksheet's attached image.

`ReplaceImage` swaps the picture's image (bytes, stream or file) and keeps its anchor,
size, crop, transparency, alternative text and hyperlink. `Remove` deletes the picture;
media another picture still shows is kept, and an emptied drawing is removed:

```csharp
ExcelImage logo = sheet.GetImage("Logo")!;
logo.ReplaceImage(File.ReadAllBytes("logo-2027.svg")); // SVG gets a PNG fallback
sheet.GetImage("Draft stamp")?.Remove();
```

### Shapes and text boxes

`AddShape` draws a preset shape or text box with the same one-cell, range and absolute
anchors as `AddImage`. `sheet.Shapes` reads shapes on loaded workbooks, including the
colors they take from the workbook theme, and every value can be changed in place:

```csharp
ExcelShape note = sheet.AddShape("E2:H6", new ExcelShapeOptions {
    TextBox = true,
    Fill = OfficeColor.White,
    StrokeColor = OfficeColor.FromRgb(0x1F, 0x38, 0x64),
    TextRuns = new List<ExcelRichTextRun> {
        new("Summary\n") { Bold = true, FontSize = OfficeLength.Points(14) },
        new("Revenue grew 12%")
    }
});
sheet.AddShape(OfficeLength.Points(10), OfficeLength.Points(300), new ExcelShapeOptions {
    ShapeType = OfficePresetShapeType.Line, Width = OfficeLength.Points(200), Height = OfficeLength.Zero,
    StrokeColor = OfficeColor.Gray, StrokeDashStyle = OfficeStrokeDashStyle.Dash
});

foreach (ExcelShape shape in sheet.Shapes) {
    Console.WriteLine($"{shape.Name}: {shape.ShapeType} '{shape.Text}' fill {shape.Fill?.Kind}");
}
note.Text = "Approved";
note.ShapeType = OfficePresetShapeType.RoundRectangle;
note.MoveTo(10, 2);
```

`Fill` takes a solid color, a linear or path gradient, a preset pattern or a
stretched picture. `AddConnector` joins two shapes (or two points) with a straight,
elbow or curved connector, and `GroupShapes` groups shapes, pictures, connectors
and groups so they move and resize together:

```csharp
ExcelShape start = sheet.AddShape("B2:C4", new ExcelShapeOptions {
    Fill = OfficeShapeFill.LinearGradient(90, OfficeColor.White, OfficeColor.FromRgb(0x1F, 0x38, 0x64))
});
ExcelShape end = sheet.AddShape("F8:G10", new ExcelShapeOptions {
    Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.DarkUpwardDiagonal, OfficeColor.Navy, OfficeColor.White)
});
ExcelConnector link = sheet.AddConnector(start, end, new ExcelConnectorOptions {
    Kind = OfficeConnectorKind.Elbow, EndArrow = OfficeLineMarkerKind.Triangle
});
ExcelGroupShape flow = sheet.GroupShapes(new ExcelDrawingObject[] { start, end, link }, "Flow");
flow.MoveTo(12, 2);
flow.Size(OfficeLength.Points(300), OfficeLength.Points(120));
IReadOnlyList<ExcelDrawingObject> parts = flow.Ungroup();
```

`sheet.Shapes`, `Images` and `Connectors` list the drawings anchored directly on the
sheet; `sheet.Groups` and `ExcelGroupShape.Children` list what is inside groups. A
connected shape that is grouped or moved keeps the connector's route as authored until
Excel reroutes it. A shape drawn with custom geometry reads a null `ShapeType` until a
preset is set.

## Tables and charts from objects

`AddTable` writes a native Excel table: a header row from the property names, typed cells and the theme's table style. It returns the `ExcelTable`, and `AddChart` returns the `ExcelChart`, for further changes. `ExcelChartOptions.Row` and `Column` anchor the chart; `Width` and `Height` take an `OfficeLength`.

A cell value written into a table header also renames the schema column and updates structured references. Header names must be nonempty, unique literal text. Clearing values retains those labels; write formulas to data rows. Use `SetTableSchema` to rename several columns together. A header-only table has no data records; the first append starts immediately below its headers. Explicit blank data rows remain records.

## Bounded native inspection

`ExcelLoadOptions.AllowBinaryProjection = false` accepts XML workbook packages
and rejects XLS/XLSB before their secondary payload/model projection. The default
keeps existing binary import behavior. The inspection snapshot retains saved
values, authored formulas, comments and worksheet state without evaluating formulas.

`InspectEmbeddedPayloads(options, cancellationToken)` inventories inert package,
OLE and ActiveX descriptors and provides selected bounded `OpenRead(ordinal)`
streams. `OpenEmbeddedPayload(id, maxBytes, cancellationToken)` is the direct
single-payload convenience API. Keep the workbook open while requesting reads;
returned complete read-only streams are caller-owned and survive workbook
disposal. The [Core payload contract](officeimo.core-guide.md#bounded-embedded-payload-reads)
defines count, member, aggregate and cumulative work limits, unknown lengths and
optional hashing. `InspectVbaProjectMetadata()` inventories the part and signature
relationship without reading binary module content, with
`ModuleInspectionRequested = false`.

If OfficeIMO saves you time, please consider supporting the work through [GitHub Sponsors](https://github.com/sponsors/PrzemyslawKlys) or [PayPal](https://paypal.me/PrzemyslawKlys). PowerShell users should use [PSWriteOffice](https://github.com/EvotecIT/PSWriteOffice) for the PowerShell-facing experience.

## Stream a large export

The editable workbook model retains cells until saving. `CreateWriter` writes each
row as it arrives and retains only column definitions and workbook metadata. Use
inline strings and fixed column sizing; shared-string collection and automatic
sizing are rejected because they require retaining values.

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using System.Linq;

var events = Enumerable.Range(1, 1000).Select(id => new { Id = id, Name = $"Event {id}" });
using var writer = ExcelDocument.CreateWriter("events.xlsx", new ExcelWriterOptions { CreateTable = true, Theme = OfficeTheme.Modern });
ExcelDataSetImportResult written = writer.WriteTable("Events", events);
Console.WriteLine($"{written.RowCount} rows written to {written.SheetName}!{written.Range}");
```

`WriteTable` also accepts a `DataTable` or forward-only `IDataReader`, and
`WriteTableAsync` writes an `IAsyncEnumerable<T>`. Each call returns the final sheet and table names, occupied range, row count and column count. Readers remain caller-owned. An
explicit header list and row callback supports schemas without reflection. Each
call creates another worksheet; each source is consumed once. Dispose completes
the package. File destinations are replaced atomically after successful output;
a failed or cancelled source discards the staged file. No table calls leave a
file destination unchanged. Stream destinations support non-seekable output and
stay open after completion; set `LeaveOpen = false` in `ExcelWriterOptions` to close them.

The writer gives every row and cell an explicit `r` reference, as Excel does. Set
`IncludeCellReferences = false` in `ExcelWriterOptions` to leave them out: the
package is roughly half the size, writing is faster, and Excel still opens the
file. Some other readers and tools require cell references, so they stay on by
default.

## Loading, cell borders and report sheets

When a workbook comes from an untrusted source, pass the bounded load profile before parsing it:

```csharp
using var incoming = ExcelDocument.Load("upload.xlsx", ExcelLoadOptions.UntrustedDefaults);
```

This profile rejects macros, embedded payloads, ActiveX, and external relationships. Ordinary load options retain compatibility with workbooks containing those parts; `PackageSecurity` can be set explicitly for a different policy. Without it, a load refuses only a package that unpacks to more than 1 GiB and more than 200 times its size; `FileBacked` loads have no such limit.

Retain original-package evidence without a second file read:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Load("review.xlsx", new ExcelLoadOptions {
    AccessMode = OfficeDocumentAccessMode.ReadOnly,
    PackageSecurity = new OfficePackageSecurityOptions { MaxPackageBytes = 64L * 1024 * 1024 },
    CaptureSourcePackageSecurity = true
});
Console.WriteLine(workbook.SourcePackageSecurityReport?.ContainerKind);
Console.WriteLine(workbook.SourcePackageSecurityScope);
var loadedSafety = workbook.InspectContentSafety();
```

Capture uses the loader's source bytes and retains their physical scope, including
an encrypted outer container where applicable. Later model edits do not rewrite
that report. Loaded-content safety inspection examines the current workbook without
reopening, saving, recalculating formulas or refreshing external links. Structural
findings and saved values remain evidence; they do not verify signature validity
or establish a safe workbook. Source capture is opt-in, and load/import budgets
still apply.

For ordinary workbook work, use `ExcelDocument.Create(...)` or
`ExcelDocument.Load(...)`, edit the same document through its sheets, then call
`Save()`. Use `ExcelDocument.OpenReader(...)` when you only need forward-only
rows. Formula calculation, dynamic arrays, and pivot materialization are
operations on that workbook model when a report needs them; they are not
alternate ways to open a workbook.

Set selected cell edges with `sheet.Cell(1, 1).Border(ExcelCellBorders.Bottom, ExcelBorderStyle.Thick, "FF0000")`, or every cell of a block with `sheet.Range("A1:D1").Border(...)`. The other edges, font, fill and number format remain intact. `ExcelBorderStyle.None` explicitly clears the selected edges; `SetBorder(style, color)` without edges applies to all four sides. Cell coordinates are one-based.

Write typed rows into editable native tables, or stack report content on a worksheet:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var document = ExcelDocument.Create("report.xlsx");
var sheet = document.AddSheet("Data");
var table = sheet.AddTable(new[] { new { Name = "Alpha", Value = 42 } },
    new OfficeTableOptions { Name = "Measurements" });
var report = document.AddSheet("Summary").Report();
report.Section("Measurements");
report.AddTable(new[] { new { Name = "Alpha", Value = 42 } });
report.BulletedListWithFill(new[] { "Review measurements" }, OfficeColor.Parse("#FFF4CE"));
report.KpiRow(new (string Label, object? Value)[] { ("Measurements", 1) },
    labelFill: OfficeColor.Accent1);
report.SectionLegend("Status", new[] { "Status", "Meaning" },
    new[] { new[] { "Ready", "Reviewed" } },
    new System.Collections.Generic.Dictionary<string, OfficeColor> {
        ["Ready"] = OfficeColor.Success
    }, headerFill: OfficeColor.Accent2);
report.ConditionalColorScale("B2:B10", OfficeColor.Parse("#FFF0F0"), OfficeColor.Success);
report.ConditionalDataBar("C2:C10", OfficeColor.Accent1);
document.Save();
```

Report fills and conditional colors use `OfficeColor`. Omitting `labelFill` or
`headerFill` uses the report's key fill; legend dictionaries keep their own key
comparer. Native theme roles such as `Accent1` stay linked to the workbook theme.
`Success`, `Warning` and `Danger` use the report theme's literal palette colors.

## What it does

- Creates and edits workbooks, worksheets, cells, ranges, tables, styles, hyperlinks, formulas, names, comments, images, charts, filters, and page setup.
- Reads tabular values through the forward-only `ExcelDocument.OpenReader(...)` API and typed `ExcelSheet.RowsAs<T>(...)` helpers. Numeric cells and formula caches retain stored double precision across range, streaming, and typed reads; numeric-looking text retains its text type.
- Edits loaded workbooks through the normal worksheet, cell, range, table, and report APIs.
- Handles practical workbook hygiene such as table/filter conflicts, safe table names, deterministic save order, and feature inspection.
- Renders supported numeric display formats consistently in PDF and image export, including mixed fractions that retain whole values beyond `Int64`, optional decimals, scientific mantissa precision and exponent sign/case/padding, and red negative-number sections. Quoted or escaped exponent letters and decimal points remain literals. Numeric-looking text retains its type, contents, and font color. Other number-format colors are not projected.
- Renders common date/time and elapsed formats through the same formatter in PDF and image export. Custom patterns retain date separators, quoted or escaped labels, 12-hour markers, elapsed unit padding, and selected negative or conditional sections. Fractional seconds support one to seven digits and round across component boundaries. Month and weekday names use invariant English; locale directives and alternate calendars are not localized.
- Applies optional shared package-security policy before parsing Open XML, XLSB, or compound XLS files.
- Includes parallel execution controls for heavy export and autofit workloads while serializing the Open XML mutation phase safely.

## Performance evidence

For reports written cell by cell, group formatting in `sheet.Batch(target => { ... })`. Repeated styles share indexed lookups, and ordinary formatting writes the stylesheet once when the batch ends, including gradient fills, named-style definitions, conditional-format styles and legacy XLS style projection. Batches can edit other worksheets in the same workbook, including cell values and formulas. Transactional operations retain the snapshot flushes needed for rollback. Layout and report metadata changes, including merges, filters, comments, table settings, view options, protection and text replacement, reach the package at `document.Save(...)`. Setters with an explicit `save` argument retain that option; use `save: false` in repeated outline calls. For many threaded comments, use `AddThreadedComments(...)` to write comments and person metadata together.

Automatic date and duration formatting uses the current named-style definition, including after a style is redefined on another worksheet. Existing cells with their own formatting overrides retain those overrides.

Header lookups and text searches share their cache state across wrappers for the same worksheet, including when `SheetCachingEnabled` is false. Header names follow the current number format and date-reading options; custom value converters run for each requested header read.

`SetWrapText` on cells and ranges and automatic wrapping for multiline values preserve existing alignment and other formatting. Styled hyperlinks preserve the cell's alignment, protection and other font details while applying blue text and an underline. For XLSX output, `ExcelSaveOptions.ValidatePackage` validates the encoded package before writing the destination, including when a fast package writer is used. XLS output isn't checked, and native XLSB output rejects the option before writing. The fast writers are chosen automatically and favor write throughput over ZIP size.

OfficeIMO.Excel is optimized for fast tabular reads and writes, but it is not
only a streaming data pipe. The same first-party model authors and edits styles,
tables, formulas, charts, pivots, conditional formatting, validation, images,
templates, protection, print settings, headers and footers, and both `.xlsx`
and the supported legacy `.xls` subset.

Performance claims use validated outputs and record the workload, package versions, runtime, operating system, processor, warm-up, iterations, allocations, and source provenance. Windows, Linux, and macOS remain separate evidence lanes; missing platforms stay visible rather than being inferred from another operating system.

Use the [benchmark website](https://officeimo.com/benchmarks/) for dated comparison snapshots and their recorded environments. The [benchmark harness](../Sources/OfficeIMO.Excel.Benchmarks/README.md) documents reproducible local runs, workload validation, allocation evidence, and data publication. Benchmark-only libraries remain isolated from the `OfficeIMO.Excel` runtime package.

The [opt-in tabular comparison suite](../Sources/Benchmarks/ExcelReaderTyped/README.md)
covers typed and raw reads, shared strings, native workbook writes, real-data
files, CSV, Arrow, and ADO.NET consumers. It validates every field and records
API differences separately from equivalent-work comparisons.

## Examples

The quick start covers the smallest workbook. These examples show common read, write, reporting, and automation workflows that belong in `OfficeIMO.Excel`.

### Read rows by header

```csharp
using var reader = ExcelDocument.OpenReader("input.xlsx", new ExcelReaderOptions {
    SheetName = "Data"
});

while (reader.Read()) {
    Console.WriteLine(reader["Name"]);
}
```

### Work with legacy XLS workbooks

```csharp
using var document = ExcelDocument.Load("legacy.xls");
ExcelFeatureReport report = document.InspectFeatures();

document.Save("converted.xlsx");
document.Save("native-copy.xls");

OfficeIMO.OfficeConverter.Convert("legacy.xls", "converted.xlsx");
OfficeIMO.OfficeConverter.Convert("openxml.xlsx", "native-copy.xls");
```

BIFF8 `.xls` files load through the normal `ExcelDocument.Load` entry point.
Supported cells, formulas, styles, names, comments, filters, validations,
conditional formatting, layout, protection metadata, document properties,
images, drawings, tables, and chart sheets project into the normal OfficeIMO
model. Unsupported sheet kinds, VBA, embedded OLE content, signatures, and
unprojected BIFF records are reported through the legacy import diagnostics
instead of being silently dropped.

Native `.xls` save uses the same `Save("*.xls")` path as other OfficeIMO saves.
Imported BIFF8 workbooks retain their native chart sheets, VBA streams, embedded
content and other compound streams during supported cell and worksheet edits.
The preserving writer supports new and deleted cells, value/type changes,
encodable formulas, rich text and styles, worksheet rename/add/remove/reorder,
and save-time calculation policies. Plain and supported encrypted sources use
the same path, with plain or password-to-open output. Worksheet structure edits
keep native references, local-name scopes, chart carriers and VBA document-host
identities coherent. Signed sources and unsupported feature edits remain guarded.
See the [preserving profile](../Docs/officeimo.excel.legacy-xls-compatibility.md#preserve-imported-biff8-workbooks)
for format limits, retained-content boundaries and native Excel evidence.
When a workbook contains a feature outside the supported BIFF8 writer subset,
OfficeIMO throws a preflight error with the unsupported feature name so the
caller can save as `.xlsx`, remove the feature, or choose a different workflow.
`OfficeIMO.OfficeConverter.Convert(...)` uses those same load and save paths and blocks
legacy sources with unsupported or preserve-only content by default. Set
`LossPolicy = OfficeLossPolicy.Report` on `ExcelSaveOptions`
only after reviewing that loss. See
[XLS and XLSX compatibility](../Docs/officeimo.excel.legacy-xls-compatibility.md) for
the current capability matrix and safety contract. Use the
[migration guide](Migration/3.5-and-earlier.md#legacy-doc-and-xls-api-changes) for canonical API replacements.

### Recover Excel 2–4 worksheets

Use `ExcelDocument.Load` to open raw BIFF2, BIFF3, and BIFF4 worksheets or an Excel 4 BIFF4 workbook. The returned Excel model can be inspected, edited, and saved to a separate XLSX. Use the load-report overload to review which records and features were omitted. The data reader accepts the same profiles from a workbook stream or an XLS path. Use an XLW path for a BIFF4 workbook.

The supported cells include numbers, text, booleans, errors, explicit blanks, and formulas with their original typed results. Arithmetic, comparison, concatenation, local cell and area references, and the supported built-in function tokens become editable Excel expressions. The importer retains each cached result without evaluating the expression. BIFF4 ARRAY records with complete cached member groups and supported expression tokens become fixed XLSX array formulas with their original cached values. The unchanged Excel 4.0 workbook in the [native fixture provenance](../Sources/OfficeIMO.TestAssets/Documents/LegacyXlsCorpus/apache-openoffice-testdocs/sources.json) qualifies five groups and twenty cached values: scalar constants, relative and absolute area references, and matrix-function expressions. Array constants, incomplete groups, early external/name references and shared formulas retain their stored results with affected-cell diagnostics. BIFF2/3 array groups remain unqualified. Source token arrays are limited to 8,192 bytes and resulting formula text to 8,192 characters.

XF and FONT records retain font family, size, colour and face flags, horizontal and vertical alignment, wrapping and BIFF4 text orientation, fill patterns and colours, borders, cell protection flags, and number formats. BIFF2.0 cells without an XF table retain their defined inline formatting through the same style model. Cell XF inheritance uses the shared legacy Excel style model. Row heights, column widths, hidden state, outlines, row and column styles, default dimensions and the BIFF4 global width mask are projected to the editable worksheet. Excel 2–4 provides a sixteen-colour palette. Supported column widths retain their encoded character units. Positive heights above 409 points and widths above 255 characters are bounded to those editable limits and carry layout-loss diagnostics. Authored zero column widths use the editable default width with a loss diagnostic; zero row heights and explicit row visibility are retained independently. Physical-width fidelity for BIFF4 workbook sheets with different default-font metrics is not qualified.

BIFF4 workbook import reads the named, embedded worksheets in source order. Chart sheets, embedded charts, Excel 4 macro sheets, executable objects, external workbook paths and unprojected records carry loss diagnostics. The importer keeps those records inert. Defined names and workbook links remain outside the supported editable profile.

The importer bounds source bytes, cells, records, and text. Truncated or inconsistent workbook boundaries fail before a result is returned. When the early BIFF byte ceiling is stricter than `PackageSecurity.MaxPackageBytes`, a load throws `OfficeLimitExceededException` with the `LimitName` `MaxLegacyInputBytes`; when the package ceiling is the tighter one, or both are equal, the name is `MaxPackageBytes`. Save to a separate XLSX path or a separate stream using the XLSX format. Set `ExcelSaveOptions.LossPolicy = OfficeLossPolicy.Report` only after reviewing any reported loss. Password-encrypted XLSX uses the same destination and loss rules. The source stays detached and `SaveOnDispose` is unavailable.

### XML Spreadsheet 2003 data interchange

`Load` and `LoadAsync` recognize a standalone XML Spreadsheet 2003 file by its
`Workbook` root and read it into the normal editable workbook model;
`SourceFormat` is `ExcelFileFormat.SpreadsheetMl2003`. `Save` writes the format
for a `.xml` path, and for a stream or `ToBytes` when `ExcelSaveOptions.Format`
is `ExcelFileFormat.SpreadsheetMl2003`.

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Load("archive.xml", new ExcelLoadOptions {
    OnReport = report => {
        foreach (var diagnostic in report.Diagnostics) Console.WriteLine(diagnostic.Message);
    }
});
workbook.Save("editable.xlsx");

// Writing XML refuses content the format can't hold unless the loss is accepted.
OfficeConversionReport exported = workbook.Save("exchange.xml",
    new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report });
```

A stream load leaves the stream open, and the workbook stays detached from it. A workbook loaded from a
path saves back to it as XML. `SaveOnDispose` and password protection are not
available for XML.

The workbook profile carries multiple worksheets, sparse coordinates, typed cells,
ordinary formulas with cached values, date serials and number formats. It maps
inherited fonts, pattern fills, borders, alignment and cell protection into the
existing workbook style model. It also carries row heights, column widths and
styles, hidden rows/columns/sheets, merged cells, scoped names, comments,
hyperlinks, ordinary print settings and frozen panes. The supported rich-text
subset includes bold, italic, underline, strike, subscript/superscript and font
name, size and colour. The shared syntax owner converts ordinary R1C1 formulas
to A1 on import and back on export without calculating them. Dates use the
workbook's 1900 or 1904 epoch.

Review the load and save reports before accepting conversion. Charts, pivots,
modern Excel tables, conditional formatting and other unimplemented metadata
are reported as omissions. Theme colours are resolved to RGB; theme identity
is reported as lost. Native Excel can quantize XML font colours to its legacy
palette even when the XML retains the requested RGB. This is not a general
pixel-fidelity or complete XML Spreadsheet feature claim.

Column dimensions in XML are points; Open XML stores font-dependent character
widths. Installed default-font metrics drive the conversion. If that font is
unavailable, the report states the digit width used instead. Set
`DefaultFontMaximumDigitWidth` on `ExcelLoadOptions` or `ExcelSaveOptions` when the target
font's measured maximum digit width at 96 DPI is known. The native fixture
cohort uses its observed eight-pixel width; that observation is not a universal
font default.

Native XML Spreadsheet coordinates are limited to 65,536 rows and 256 columns.
An invalid or overlapping merge is rejected before returning a workbook.
Export rejects covered merged-cell data that the target format would discard.
`ExcelLoadOptions` bounds the bytes (`MaxLegacyInputBytes`), stored cells,
worksheets, styles, defined names, XML elements and depth; `ExcelSaveOptions`
bounds the written XML and the workbook snapshot it comes from. Both honour
cancellation. DTDs and external XML entity
resolution are disabled. The [fixture corpus](../Sources/OfficeIMO.TestAssets/Documents/SpreadsheetXmlCorpus/README.md)
distinguishes native producer, native consumer and managed round-trip evidence.

### Exchange worksheet rows as XML and other data

Worksheet rows to and from JSON, YAML, TOML, XML, CSV and TSV live in
`OfficeIMO.Data.Conversions.Excel`. `ExcelSheet.ToXml` returns the rows of a
sheet or of `DataConversionOptions.Range` as an `XDocument`, using cached cell
values. `ExcelSheet.ImportData` writes data rows into an existing worksheet at a
given position, with the column names as the first row. Text stays literal, so
leading zeroes and formula-looking strings are kept as text. The data is read
and converted before the worksheet changes.

```csharp
using System.Xml.Linq;
using OfficeIMO.Data.Conversions;

XDocument xml = source.ToXml(new DataConversionOptions { Range = "A1:B20" });
target.ImportData(xml, startRow: 3, startColumn: 2, new DataConversionOptions { Select = "root.item" });

using FileStream orders = File.OpenRead("orders.json");
target.ImportData(orders, DataFormat.Json, startRow: 30);
```

This is separate from XML Spreadsheet 2003 workbook conversion above.

### Import additional legacy spreadsheet formats

`ExcelDocument.Load` also opens selected Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK (`.slk`), and DIF (`.dif`) sources. It recognizes them by content when the input is not an Excel package, XLS workbook or XML spreadsheet, so ordinary XLSX loads are unchanged. No additional package is required. Set `AllowBinaryProjection = false` to refuse these families.

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using ExcelDocument workbook = ExcelDocument.Load("archive.wk1", new ExcelLoadOptions {
    OnReport = report => {
        foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
            Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
        }
    }
});
foreach (var cell in workbook.Inspect().Worksheets[0].Cells) {
    Console.WriteLine($"R{cell.Row}C{cell.Column}: {cell.Formula ?? cell.Value}");
}

workbook.Save("archive.xlsx");
```

The import never saves back to these source formats, executes macros, activates embedded objects, or resolves and refreshes external links. The workbook it returns is not associated with the source file, so saving needs an explicit `.xlsx` destination. The load report starts with a `legacy-spreadsheet-imported` diagnostic naming the detected profile and whether recovery was structured or salvage, followed by feature-level findings; `LossPolicy = OfficeLossPolicy.Fail` refuses a lossy import. Existing Excel converter packages can export the workbook to ODS, CSV, HTML, or PDF.

#### Profile coverage

| Family/profile | Quality | Recovered today | Explicit boundary |
| --- | --- | --- | --- |
| Lotus 1-2-3 WK1 `0x0406` record streams | Structured | empty workbooks, cells, labels, numbers, finite formula caches, bounded RPN formula translation, names, selected number formats, alignment, and chart metadata | WK1 is projected as one source sheet; unsupported formula tokens retain the cache with a diagnostic |
| Lotus later record streams with BOF `0x1000`, `0x1002`, or `0x1005` | Structured | multiple sheets, sheet names, cell addresses, extended and compact numbers, comments, alignment, and bounded RPN formulas with sheet references | other BOF generations remain salvage; styles, names, charts, and application data after EOF are not reconstructed; unsupported formulas retain available caches |
| Quattro Pro DOS WQ1/WQ2 record streams | Structured | sheet identifiers, cells, finite cached values, names, alignment, and chart metadata | WQ formulas retain cached values with a diagnostic |
| Quattro Pro WB1 `0x1001` | Structured | sheets and names, cell addresses, labels, numbers, caches, and bounded formulas with local or internal-sheet cell/range references | WB2/WB3 and QPW remain salvage; named/external/collection formula references, advanced formatting, and charts are not reconstructed |
| Microsoft Works DOS WKS `0x0404` record streams | Structured | cells, cached values, safe formulas, names, selected number formats, alignment, and chart metadata | DOS profile only |
| Microsoft Works Windows WKS (`0x00FF` BOF, `0x0404` payload) | Structured | cell addresses, labels and text continuations, single/double-precision numbers, caches, and bounded formulas | compound/XLR profiles remain salvage; Windows styles, print/database metadata, and charts are not reconstructed |
| Later Lotus 123, Quattro QPW, and Works XLR/binary profiles | Salvage | bounded text/tabular runs and compound-content safety inventory where applicable | workbook structure, formulas, names, comments, advanced formatting, and charts are reported as unavailable |
| Microsoft Multiplan DOS 1-3 | Salvage | bounded text and tabular runs | cell zones, formulas, names, formats, comments, and charts are not yet semantically decoded |
| SYLK `sylk-stored-values` | Structured | one worksheet, explicit blanks, sticky cell coordinates, literal quote runs, finite numbers, booleans, and valid stored formula/matrix/table values | formulas and shared/matrix/table behavior are omitted without evaluation; missing caches become blank cells with loss diagnostics; standard error markers become literal text with a diagnostic; styles, number formats, widths, names and other unsupported records are reported as omitted; character escapes other than line breaks and the historical SCALC3 string dialect are rejected |
| DIF `dif-row-values` | Structured | source row order, quoted/multiline text, finite numbers, booleans, and table-name metadata | DIF carries values rather than formulas or formatting; `NA`/`ERROR` become literal text with a diagnostic; unsupported topics and dimension mismatches are reported; transposed header counts never transpose the data |

The later Lotus, WB1, and Windows WKS readers use separate record and formula layouts. `RequireStructured = true` accepts these selected profiles and rejects salvage-only generations. Independent upstream Lotus 98, Quattro WB1, and Works Windows fixtures exercise import and XLSX save/reopen; the older later-Lotus BOF variants also have specification-built numeric/formula checks. Text outside the qualified ASCII profile is replaced with a diagnostic. Review `Report.Findings` before using a converted workbook for calculations.

Structured WK-derived profiles accept a valid BOF/EOF workbook with no cells and currently require ASCII text. Formula translation is allow-listed, bounded, charged against the import-wide text budget, and never evaluates the source expression. Unsupported tokens retain only a finite cached value with a loss diagnostic. `Structured` means the record stream passed the profile grammar, not that conversion is lossless; inspect the load report, or set `LossPolicy = OfficeLossPolicy.Fail` when salvage recovery, inert content, or any known approximation must fail the workflow.

SYLK and DIF load from a path or a caller-owned stream like any other workbook. Detection checks the content signature; an extension alone is insufficient. Stream loading starts at the current position and leaves the stream open. Input bytes, physical records, cell count, and retained text are bounded by `ExcelLoadOptions.LegacyImport.Limits`; oversized cells, non-finite numbers, duplicate SYLK cell definitions, missing terminators, and data after a terminator are rejected. Source dimensions do not allocate blank grids. SYLK records accept at most 64 fields; omission reports retain at most 64 distinct record/topic kinds and an overflow notice.

Text without a BOM uses Windows-1252. Set `TextEncoding` explicitly for a different source encoding; a Unicode BOM takes precedence, and invalid encoded text fails instead of being silently replaced. Quoted formula-looking text remains literal in the returned workbook. Numeric date values remain numbers because source formatting is omitted.

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Legacy;

using ExcelDocument workbook = ExcelDocument.Load("archive.slk", new ExcelLoadOptions {
    LegacyImport = {
        RequireStructured = true,
        TextEncoding = System.Text.Encoding.UTF8,
        MaxInputBytes = 16 * 1024 * 1024,
        Limits = new LegacyImportLimits { MaxItems = 50_000 }
    },
    LossPolicy = OfficeLossPolicy.Fail
});
workbook.Save("archive.xlsx"); // The same API accepts archive.dif.
```

The [interchange fixtures](../Sources/OfficeIMO.LegacyImport.Tests/Fixtures/TextSpreadsheets/README.md) include independently exported LibreOffice files. Their coverage is a bounded import profile, not a claim of every historical producer dialect.

### Work with XLSB workbooks

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb;

using var document = ExcelDocument.Load(
    "source.xlsb",
    new ExcelLoadOptions {
        MaxCells = 2_000_000
    });

document["Data"].Cell(2, 2).Value(1250m);
document.Save("edited.xlsb");

OfficeIMO.OfficeConverter.Convert("source.xlsb", "editable.xlsx");
```

XLSB detection uses package content rather than trusting the extension. The
importer projects supported values, formulas, styles, dates, geometry, views,
merges, names, and hyperlinks while retaining unknown BIFF12 records and
unmodified package parts. Supported cell edits use a native preservation-aware
rewrite. Unsupported mutations and save-time transforms fail before output is
written, so `.xlsx` bytes are never disguised as `.xlsb`.

Chart-sheet drawing/chart parts, workbook themes and linked VBA project parts are projected through
their original relationships without executing macros or following external links.
Native cell, formula, style and worksheet rename/add/remove/reorder operations
retain chart and VBA carriers. Structure edits update references, scoped names,
chart formulas and VBA document-host identities. Shared formula groups and fixed
array formulas retain their native semantics; save-time calculation options can
evaluate supported formulas, clear caches or request native recalculation.
Editing the retained artwork or other unsupported package content remains guarded;
use macro-compatible Open XML output for those edits. Unprojected chart-sheet view, protection and print records remain visible
in `XlsbPreservedRecords`; native preservation does not imply lossless conversion.
`MaxRelatedParts` and `MaxRelationshipDepth` bound imported chart/theme/VBA graphs in
addition to the existing decompressed-part and package budgets.

New native XLSB workbooks retain their standalone DrawingML theme, including its
color and font schemes. Themes with related payloads are rejected rather than
discarded. In a workbook loaded from XLSB the theme can be changed or reset, and
the VBA project can be added, replaced or removed. Named cell styles, dynamic
arrays, the password to modify and the ranges that stay editable on a protected
sheet can be added and changed as well. An editable range for named Windows users
is kept, and saving is refused when the ranges of its sheet were changed.

A workbook loaded from XLSX and saved as XLSB also keeps its pivot tables,
links to other workbooks, slicers and timelines with their styles, sparklines,
threaded comments, pictures in cells, linked data types, VBA project, custom XML
parts, printer settings, header and footer pictures, dynamic arrays, custom table
styles, sort orders and window position. Tables, drawings and comments can be
added to a workbook loaded from XLSB, and its slicers and timelines can be added,
changed and removed. Slicers of OLAP cubes, embedded
objects and pivot tables on OLAP or external data cannot be written yet: the save
is refused with a list of them, or leaves them out and reports each one with
`LossPolicy = OfficeLossPolicy.Report`.

New XLSB workbooks use inline text cells by default. To deduplicate repeated
text across worksheets, save with `new ExcelSaveOptions { XlsbUseSharedStrings = true }`.
Set the option to `false` to select inline strings explicitly. Shared-string
storage retains each distinct text value in memory during save. Leave the option
unset when saving an imported XLSB workbook: its original string storage and
preserved records are retained. Explicit storage changes on imported XLSB
workbooks, or on another output format, are rejected before writing the destination.

For untrusted files, capability preflight, macro and embedded-payload handling,
and DOC/XLS/XLSB loss policies, see the
[Word and Excel interoperability guide](../Docs/officeimo.word-excel-interoperability.md).

### Stream workbook rows

List worksheet names without decoding worksheet cells, shared strings, or styles:

```csharp
using var metadata = ExcelDocument.OpenReader(
    "input.xlsx",
    new ExcelReaderOptions {
        MaxWorksheets = 256,
        MaxMetadataPartBytes = 4 * 1024 * 1024
    });
IReadOnlyList<string> sheetNames = metadata.SheetNames;
```

`OpenReader(...).SheetNames` supports XLSX, XLSM, XLTX, XLTM, XLAM, XLSB, and BIFF5/BIFF8
XLS. It returns readable worksheets in workbook order and applies
`MaxInputBytes`, `MaxWorksheets`, `MaxMetadataPartBytes`, and the configured
cancellation token before worksheet data is opened.

Modern XML read APIs report configured input, metadata, shared-string, dense-range,
and data-reader buffering ceilings as `OfficeLimitExceededException`.
Its `Owner` is `excel`; `LimitName` and `Maximum` identify the effective native
ceiling. Malformed package content retains its existing error contract. The
bounded decrypted-package check uses the canonical `encryption` owner.

Input and metadata admission applies while opening package input. Readers over an
already-loaded mutable model do not reapply those checks to its earlier load.
`MaxRangeCells` bounds dense range APIs; it does not cap the total cells delivered
by row streaming. `MaxXmlDataReaderBufferedCharacters` applies to the XML data-reader
buffer, rather than every workbook extraction path or total process memory.

```csharp
using OfficeIMO.Excel;

using var reader = ExcelDocument.OpenReader("input.xlsx", new ExcelReaderOptions {
    SheetIndex = 0,
    A1Range = "A1:B1000",
    NumericAsDecimal = true
});
Console.WriteLine(reader.CurrentSheetName);
while (reader.Read()) {
    string name = reader.GetString(reader.GetOrdinal("Full Name"));
    decimal value = reader.GetDecimal(reader.GetOrdinal("Value"));
    Console.WriteLine($"{name}: {value}");
}
```

XLSX numeric cells and cached numeric formula results use invariant number notation,
so `1.5` remains `1.5` when `ExcelReaderOptions.Culture` is `de-DE`. The configured
culture remains the fallback for legacy localized numeric text and controls
conversions from string cells. `CellValueConverter` receives
the original decoded text and the configured culture before built-in conversion.

Worksheet rows and cells come from the worksheet's direct `sheetData` content.
Inline and shared strings include visible text and rich runs. Extension payloads
and phonetic guidance do not add cells, shift shared-string indexes or append text.

`OpenReaderAsync` reads local files and the remaining bytes of a readable stream
using asynchronous I/O, bounded by `MaxInputBytes`. Workbook validation and worksheet
discovery then run synchronously. Caller-owned streams stay open, and seekable streams
return to their original position after input is read. The opening cancellation token
and the token in `ExcelReaderOptions` remain active for the returned reader.

On .NET 8 and later, `ReadAsync`, `NextResultAsync`, and `RowsAsAsync<T>` propagate
cancellation through the native workbook reader:

```csharp
using OfficeIMO.Data;

await using var reader = await ExcelDocument.OpenReaderAsync("input.xlsx", new ExcelReaderOptions {
    SheetName = "Data"
}, cancellationToken);

await foreach (InvoiceRow row in reader.RowsAsAsync<InvoiceRow>(cancellationToken)) {
    await ProcessAsync(row, cancellationToken);
}
```

### Shorten the first use in a process

Most of the time for the first workbook in a new process is just-in-time
compilation. Short-lived apps, such as command-line tools and serverless
functions, can publish with ReadyToRun:

```xml
<PropertyGroup>
  <RuntimeIdentifier>linux-x64</RuntimeIdentifier>
  <PublishReadyToRun>true</PublishReadyToRun>
</PropertyGroup>
```

On .NET 10 on an Arm64 Mac, the first read, write, or load and save took 27–40%
less time. The published app is larger. Apps that keep running gain only on
their first workbook.

### Password-to-open output

`Save(path, new ExcelSaveOptions { Password = password })` selects XLSX/XLSM, XLSB or XLS from the destination
extension. For a stream, select the physical format explicitly:

```csharp
using var document = ExcelDocument.Create();
document.AddSheet("Data").Cell(1, 1).Value("Protected workbook");
document.Save("protected.xlsb", new ExcelSaveOptions { Password = password });
using var output = new MemoryStream();
document.Save(output, new ExcelSaveOptions { Password = password, Format = ExcelFileFormat.Xls });
```

XLSX/XLSM and XLSB use Agile Office package encryption. XLSB contains a native
BIFF12 package. XLS uses classic BIFF8 RC4/MD5 with a password of 1–15 UTF-16 code
units. Imported protected auxiliary entries retain RC4 CryptoAPI on encrypted
saves, including password rotation, instead of becoming clear compound streams.
Explicit plaintext output still restores those entries. These legacy algorithms
provide weak protection; choose XLSX or XLSB for
modern password-to-open encryption. XLS encryption does not encrypt VBA project
streams or all compound-file metadata, as defined by the format. Retained pivot
cache and revision BIFF streams are encrypted with their own stream positions and
record-specific plaintext fields. Supported encrypted-source metadata is decoded
for preservation; passwords are used for the operation and are not retained by
the document. An explicit encrypted save can rotate the password.

Encryption retains each native encoder's feature and loss-policy limits.
`MaxInMemoryPackageBytes` also bounds native BIFF serialization and XLSB
intermediate parts before their output buffers grow; it is not a total process
memory budget. The
included XLS/XLSB worksheet controls and imported chart/macro preservation controls
open in native Excel without repair with macros disabled. This qualifies the
documented edit profiles; macro execution and arbitrary workbook features remain
separate. Password-to-modify
and worksheet/workbook protection are separate from password-to-open encryption.

After encrypting the associated file or stream, automatic persistence is disabled
so disposal cannot replace the encrypted output with plaintext. No password is
retained. Set `ExcelSaveOptions.Password` explicitly for later changes; an ordinary explicit
`Save` writes an unencrypted file. Exporting to a different stream keeps the
original destination's persistence policy.

`OpenReader` with `ExcelReaderOptions.Password` opens Office Open XML workbooks protected by Agile
or ECMA-376 Standard (AES-128, AES-192 or AES-256) encryption from a file, byte array, or the
remaining bytes of a readable stream. `Load` with `ExcelLoadOptions.Password` accepts the same
encryption. The decrypted package determines the XLSX or XLSB format. Agile package integrity is
always verified; Standard encryption has no integrity data. Saving with a password always writes
Agile encryption. Legacy XLS password encryption uses `ExcelLoadOptions.Password`.

```csharp
using var reader = ExcelDocument.OpenReader(
    "protected.xlsx", new ExcelReaderOptions {
        Password = password,
        MaxInputBytes = 64L * 1024 * 1024
    });
while (reader.Read()) {
    Console.WriteLine(reader.GetValue(0));
}
```

Opening buffers the complete encrypted input and decrypted package. Each has its
own size check against `MaxInputBytes`; the limit is not a combined memory budget.
The ordinary package-part, row and schema limits also apply. Options are copied
when opening starts. Caller-owned streams remain open, and seekable positions
are restored after input is read, including on failure.

`OpenEncryptedDataReaderAsync` supports local paths and streams. It uses
asynchronous input, then performs cancellable decryption, integrity verification
and workbook discovery synchronously. Its opening cancellation token and the
token in `ExcelReaderOptions` remain active for the returned reader.

`ExcelDocument.OpenReader` returns an `ExcelWorkbookDataReader`, the package-owned read-only entry point for
XLSX, XLSM, XLTX, XLTM, XLAM, XLSB, and BIFF8 XLS. It discovers used ranges and exposes
additional worksheets through `NextResult()`. Select one worksheet with
`SheetName` or the zero-based `SheetIndex`, and select an explicit range with
`A1Range`. `CurrentSheetName` and `CurrentSheetIndex` identify the active workbook sheet;
`CurrentResultIndex` identifies its position in the selected results. Legacy XLS is projected through
the package's existing first-party reader; use `ExcelDocument.Load` when the
workbook must be inspected, edited, or saved again. CSV provides the same typed
and ordered-parallel row-mapping contracts through the separate
`OfficeIMO.Csv` package.

For indexed native XLSX reads, `OpenReader` qualifies the complete selected
worksheet before returning. Its first shared-string cell, when present, causes
the opening scan to load the complete workbook shared-string table, checking XML
and item/count/character limits, including later unused items. This occurs before
the caller's first `Read` or value getter, even with `HasHeaderRow = false`.
First-row latency includes this opening work; the reader exposes no option to
replace it with XML count attributes or a partial shared-string table load.
See the tabular lifecycle measurements
for the first-row and full-scan evidence boundaries.

The XML streaming fallback completes a row before returning a cell value, so
scalar and bulk getters agree when cell coordinates recur or arrive out of order.
`ExcelReaderOptions.MaxXmlDataReaderBufferedCharacters` bounds this materialization
to 32 Mi characters per physical row by default. Out-of-order rows retained
together share one aggregate allowance. Raw values, formula text, inline text,
and resolved strings count conservatively, including replaced cell records.
XML preparation also bounds text read to validate shared-string indices and
shared-formula followers before returning a reader.
An over-limit read throws `InvalidDataException`; close that reader before
opening a new one with a larger limit for trusted input. Indexed UTF-8 and
SDK worksheet-chunk caches retain their existing limits. This character allowance is
not a total memory budget: the framework XML parser can buffer an individual
CDATA or attribute node before it is charged. It also does not bound objects
created by a custom converter.

For shared-string tables in the usual layout, string-cache pages are allocated as values are requested. A table of 4,096 or more strings whose declared count shows that few of them repeat is not cached: each read decodes the string again.
After disposal, one cleared offset/length index can remain available for later readers, capped at 2 MiB of entry payload plus fixed object overhead.
The retained index contains no workbook text or references to package bytes; it trades idle managed memory for lower allocation on repeated opens.

Native XLSB reading also validates the complete shared-string table before
returning the reader, including unused entries. Eligible tables retain validated
encoded text and create managed strings as values are requested. Borrowed UTF-8
reads can encode that text without first creating a managed string. Larger tables
use eager decoding when the encoded-text or entry-index optimization limits are
exceeded; the public validation limits and canonical Unicode values are the same.

On .NET 8 and later, `TryGetUtf8Text` can borrow plain UTF-8
worksheet text, normalized shared-string text, and XLSB string cells:

```csharp
using OfficeIMO.Data;
using OfficeIMO.Excel;

using var reader = ExcelDocument.OpenReader("input.xlsx");
while (reader.Read()) {
    if (reader.TryGetUtf8Text(0, out ReadOnlySpan<byte> text)) {
        ProcessUtf8(text);
    } else if (!reader.IsDBNull(0)) {
        ProcessText(reader.GetString(0));
    }
}
```

Consume the span before the next `Read`, `ReadAsync`, `NextResult`,
`NextResultAsync`, `Close`, or `Dispose` call; copy the bytes if they must live
longer. An empty text field can return `true` with an empty span. `false` means
the value cannot be borrowed, and does not identify a null. Shared strings and
XLSB strings use canonical decoded text and a bounded UTF-8 cache; encoding a
cache miss can allocate. XLSX inline text requiring XML entity, line-ending,
or rich-text decoding, formula cells, schema replay, cell converters,
UTF-16 worksheets, and legacy XLS use the ordinary getters.
The `OfficeIMO.Data.IDataReaderUtf8TextSource` capability
and `IDataRecord.TryGetUtf8Text` extension also let generic reader consumers
probe for borrowed text without converting unsupported values.

On .NET 8 and later, request `DateOnly` or `TimeOnly` explicitly through
`GetFieldValue<T>` or `RowsAs<T>`. Inferred Excel date/time columns remain
`DateTime`, so moving between target frameworks does not silently change the
reader schema. Set `ExcelReaderOptions.MappingErrorValuePolicy` to
`DataMappingErrorValuePolicy.Redact` when typed mapping failures must omit
source values and custom-converter exception details; the default is `Include`
for compatibility.

With `TreatDatesUsingNumberFormat` enabled, calendar formats use the workbook's
1900 or 1904 date system. Time-only and elapsed formats use an OLE Automation
`DateTime` as a carrier for the unshifted serial; changing the workbook date
system does not add days to a duration. Use a numeric getter or disable date
format interpretation when the application needs the original serial.
These rules apply to XLSX, XLS and XLSB tabular readers, including cached numeric
formulas. XLS import preserves the source date system and numeric serials rather
than reconstructing them from `DateTime` values.
Numeric properties mapped through `RowsAs<T>` or `RowsAsParallel<T>` also receive
the original serial, including cached formula values. A cell converter returning
`ExcelCellValue.NotHandled`, or a type converter returning `(false, null)`,
retains default conversion. Explicit converter results, including handled nulls,
take precedence. Type converters see the reader's original value before numeric
mapping uses the serial.
Explicit `RowMapper<T>` bindings also support aliases, optional source columns,
per-column culture, date formats and converters through
[`RowMappingColumnOptions`](officeimo.core-guide.md#per-column-row-mapping).
These controls apply to sequential, asynchronous and parallel projections.

`ExcelReaderOptions.EnableWorksheetPrefetch` can overlap selected XLSX worksheet
decompression with workbook metadata parsing on a spare worker. It is disabled by default,
retains the existing package-part limits, and can be slower for small or simple workbooks.
Enable it only after measuring a representative workbook on the target CPU.

On .NET 8 and later, an XLSX data reader checks a worksheet of 1 MB or more that declares its
dimension while it returns rows: a background thread decompresses and checks the part once, and
the reader receives each checked run of rows. Every returned row has been fully parsed and
validated, and peak memory stays at a few megabytes of worksheet XML whatever the sheet's size.
An invalid cell or malformed XML later in the sheet raises its exception from the `Read` that
reaches it, after the rows before it were returned; problems in content after the last row are
raised by the last `Read`. Rows the fast reader cannot prove by itself, such as formulas with
attributes, are returned once a full XML check of a second read of the worksheet has passed them,
on a second background thread. Content it cannot index, such as CDATA sections, is read on with
the general XML reader and returns the same values.
The reader's columns come from the declared dimension, which Excel and OfficeIMO's streaming
writer record, so a later cell outside it raises `InvalidDataException` at that row.

Set `ExcelReaderOptions.ValidateWorksheetBeforeFirstRow = true` when a part-way failure cannot be
handled, for example when each row is applied to a database as it is read. The reader then
validates the whole worksheet before the first row, as earlier versions did: worksheets with 64 MB
or more of XML are checked through a bounded window and decompressed a second time to return
rows, and smaller ones are held in memory. Worksheets without a declared dimension, smaller
worksheets, XLSB and XLS worksheets, `A1Range`, `CellValueConverter` and `DisplayText` always use
that mode. Reading while checking uses background threads; set `Execution.Mode` to
`ExcelExecutionMode.Sequential` to read on the calling thread only, which also validates first.

`ExcelReaderOptions.EnableSinglePassReading` returns XLSX and XLSB rows while the rest of the
worksheet is still being decompressed, holding the whole part in memory. It applies on .NET 8 and
later to worksheets of 1 MB or more, when no diagnostics or diagnostic callbacks are requested,
parallelism is not capped at one and the execution policy allows background work, with `A1Range`
and `CellValueConverter` unset: XLSX worksheets that declare their dimension, up to 256 MB, and XLSB
worksheets read with a header row, up to 64 MB. An XLSB reader takes its columns from the header
row, so a later cell outside them raises `NotSupportedException` at that row, because the default
reader would return a wider table.

### Choose automatic or ordered parallel reads

Use `RowsAsParallel<T>()` on the public forward-only reader when typed conversion
is substantial enough to repay parallel scheduling. Workbook parsing stays
single-owner while independent row snapshots are mapped concurrently and
returned in source order:

```csharp
using OfficeIMO.Data;
using OfficeIMO.Excel;

using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
    "sales.xlsx",
    new ExcelReaderOptions {
        SheetName = "Data",
        A1Range = "A1:D50001",
        InferSchema = true
    });

SalesRow[] rows = reader.RowsAsParallel<SalesRow>(
    new ParallelRowMappingOptions {
        MaxDegreeOfParallelism = 8
    }).ToArray();
```

For an `ExcelSheet`, use the explicit ordered-parallel projection API. It
supports automatic property mapping, an AOT-friendly `RowMapper<T>`, or an
`IDataRecord` factory:

```csharp
using OfficeIMO.Data;

using var document = ExcelDocument.Load("sales.xlsx");
SalesRow[] rows = document["Data"].RowsAsParallel<SalesRow>(
    "A1:D50001",
    new ParallelRowMappingOptions {
        MaxDegreeOfParallelism = 8
    }).ToArray();
```

Reader, sheet and document projections preserve source order and bound in-flight work. The
forward-only form applies to every format supported by `OpenReader`; the
`ExcelSheet` form projects an already loaded editable workbook and enables the
bounded schema inference required for safe snapshots. Set `InferSchema = true`
on a directly opened reader as shown above. A degree of one, or a schema with
provider-owned object/mutable fields, uses the sequential mapping contract.
Parsing and decompression are not claimed to run in parallel, and small or cheap
rows can still be faster sequentially.

### Table totals, headers and print settings

`ExcelTable.Totals` adds the totals row below the data, extending the table by one row, and writes a `SUBTOTAL` formula with its calculated value for each column you name; the first column is labelled `Total` when it has no function. A blank last row inside the table is used instead of growing it. When the row below the table holds a value the call throws `InvalidOperationException` rather than overwrite it. `ExcelTable.ClearTotals` removes the row again. Typed reads with `RowsAs<T>()` skip the totals row of a table that ends the read range.

```csharp
var orders = sheet.AddTable("A1:C501", hasHeaderRow: true, name: "Orders", style: ExcelTableStyle.TableStyleMedium2);
orders.Totals(new Dictionary<string, ExcelTableTotalsFunction> {
    ["Amount"] = ExcelTableTotalsFunction.Sum
});
// The table is now A1:C502 and C502 holds SUBTOTAL(109,Orders[Amount]).
```

`AddTable` right-aligns a header whose column holds only numbers, so the label sits over the values. It also gives the sheet print settings when you have not chosen any: the header row repeats on every printed page, a table wider than a portrait page prints in landscape, and one wider than a landscape page is fitted to the page width. `AutoFitColumns` re-evaluates the orientation after it changes the widths. Calling `SetOrientation` or `SetPageSetup` takes over, and the defaults stop changing.

### Calculated columns

`ExcelTable.CalculatedColumn` makes a column an Excel calculated column. The formula is stored in the table and written, with its computed value, into every data row; rows added later with `AppendDataTable` or `Resize` get it too, and so do rows added in Excel. `ClearCalculatedColumn` removes it and clears the cells that still hold that formula.

```csharp
sheet.Table("Sales").CalculatedColumn("Total", "=[@Qty]*[@Price]");
// Stored like Excel stores it: Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]
```

### Append to an existing table

Inspect named table definitions with `document.GetTables()` for the workbook or `sheet.GetTables()` for one worksheet. The snapshots include names, ranges, columns, filters and table-style metadata. An ordinary cell grid or named range is not a named Excel table.

Worksheet handles remain usable after saving, including when the save rebuilds the underlying package. You can keep an `ExcelSheet`, save the workbook, then continue editing or inspecting that worksheet. This includes saving a fresh workbook as a template or macro-enabled package and adding VBA to an open workbook. Removed worksheet handles still raise `InvalidOperationException` when inspected and cannot become handles to replacement sheets. Picture handles and captured mutation plans retain their separate package-lifetime checks.

You can also retain `Properties`, `ApplicationProperties` and `CustomProperties` across saves. Later edits update the current workbook; custom property values are immutable, so replacing one with `Set` leaves a value read earlier unchanged. After a transactional mutation rolls back, retained worksheet handles read the restored metadata and can continue changing names and visibility.

```csharp
using var document = ExcelDocument.Load("sales.xlsx");
var rows = new DataTable();
rows.Columns.Add("Revenue", typeof(decimal));
rows.Columns.Add("Region", typeof(string));
rows.Rows.Add(150m, "APAC");

document["Sales"].AppendDataTableToTable(rows, "SalesTable");
document.Save();
```

### Plan and apply structural edits

```csharp
using var document = ExcelDocument.Load("report.xlsx");
var sheet = document["Data"];

var plan = sheet.PlanInsertColumns(firstColumn: 2, count: 2);
Console.WriteLine($"{plan.AffectedCells} cells; {plan.Impacts.Count} impact groups");
ExcelMutationResult result = plan.Apply();

sheet.InsertRowsTransactional(firstRow: 5, count: 2);
sheet.DeleteColumnsTransactional(firstColumn: 8);
sheet.InsertColumns(firstColumn: 3);
sheet.Range("A2:C20").CopyTo("E2");
sheet.Range("E2:G20").MoveTo("I2");
sheet.Range("A2:C20").TransposeTo("M2");

document.Save();
```

Transactional row, column, and cell-shift edits update workbook-owned formulas
and names, tables and filters, validations, conditional formatting, merges,
links, comments, drawings, charts, sparklines, pivot sources, print definitions,
allowed-edit ranges, and ignored-error regions. Copy, move, and transpose use the
same bounded dry-run and diagnostic contract. The plain `InsertRows`, `DeleteRows`,
`InsertColumns` and `DeleteColumns` calls remap the same references and run the
same safety checks, without the plan, snapshot rollback or package diagnostics.
Formula results are marked dirty and the workbook requests recalculation on
open. Shared formulas are materialized into equivalent normal formulas before
the edit so that each member can be rewritten independently.

The operation rejects edits that would cross an array-formula boundary or
PivotTable output, remove a table header or totals row, or move a dependent
reference beyond Excel's row limit. Remove, move, or resize that owned structure
first. Configure scan, affected-cell, rollback-snapshot, and diagnostic budgets
through `ExcelMutationPlanOptions`.

### Reference-aware formulas and native cell images

`ExcelReference` parses and converts A1 and R1C1 cells, ranges, whole rows, and
whole columns and provides intersection, union, subtraction, containment, and
offset operations. `ExcelFormulaSyntaxTree` is the shared lossless rewriter used
for formulas, defined names, structured table references, chart formulas, pivot
sources, print definitions, and structural edits. `SearchFormulas` searches by
text, function, or intersecting parsed reference; formula inspection reports
authored, cached, evaluated, dirty, deferred, unsupported, and dynamic-array
state explicitly.

Use `SetInCellImage`, `GetInCellImages`, and `RemoveInCellImage` for native rich-
value images. Their metadata follows cell sorting, filtering, sizing, copying,
moving, and structural edits; they are distinct from floating drawing images.

### Floating picture hyperlinks

`ExcelImage.Hyperlink` reads, sets, changes, or removes a native DrawingML
picture click link. The target is stored in the workbook; OfficeIMO does not
open it or fetch it.

```csharp
ExcelImage picture = sheet.AddImage(2, 1, File.ReadAllBytes("photo.png"),
    new ExcelImageOptions { Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(160) });
picture.Hyperlink = new Uri("https://example.org/photos/1");
picture.Hyperlink = null; // Remove the click link.
```

Image bytes, anchors, and shared drawing relationships are preserved. Read-only
workbooks support inspection but reject mutation. Picture handles remain usable
after saving while the picture belongs to the workbook. Removing the picture or
its worksheet invalidates its handles; a new worksheet with the same name does
not restore them.
SVG image export preserves targets allowed by the shared safe-link policy and
reports unsupported interactive targets. Raster output retains the picture
without click behavior.

### File-backed editing for large workbooks

```csharp
const long packageBudget = 2L * 1024 * 1024 * 1024;
using var document = ExcelDocument.Load(
    "large-report.xlsx",
    new ExcelLoadOptions { FileBacked = true, MaxInputBytes = packageBudget },
    cancellationToken);

document["Data"].Cell(2, 2).Value("Updated");
document.Save(new ExcelSaveOptions { MaxTemporaryPackageBytes = packageBudget });
```

The `FileBacked` option stages the editable Open XML package in an owner-only temporary
file, copies with fixed memory and deterministic cancellation, and honors load
and Open XML part limits. The normal `Load`, direct writer, streaming reader,
and unchanged-package fast paths are unchanged. Load XLS and XLSB files without
`FileBacked`.

Use it for large `.xlsx` files loaded from a path. It needs temporary disk space for
copies of the workbook, and saving also needs room for new files beside the
destination while those copies still exist. Password-protected files are decrypted
in memory, so the option saves nothing there.

### Validation lists and typed reads

Excel rejects values outside a new rule, with or without an error text. Set `ShowErrorMessage` to `false` in `UpdateDataValidations` to let it accept any value and keep the rule as a hint. `SetDataValidationMessages` keeps that setting unless it gets an error text. Rules read from a file keep the setting of the file.

```csharp
sheet.Range("B2:B100").Validation().List("Office", "Remote");
sheet.UpdateDataValidations("B2:B100", rule => rule.ShowErrorMessage = false); // other values are accepted
```

Inline lists allow up to 4,095 characters, including commas, in XLSX and XLSB, and 255 in XLS. Use a worksheet range or named range for longer lists or items containing commas. A range between the results of functions, such as `INDEX(...):INDEX(...)`, is stored as a defined name of that worksheet, because Excel accepts it only there. An XLS file stores every rule formula that refers to another worksheet this way. A file that already has a list Excel refuses keeps it when it is saved in the same format; other formats leave it out and report it under `LossPolicy`. Rules whose formulas refer to another worksheet are stored in the Office 2010 validation extension, as Excel does; `GetDataValidations()` reads both forms. `UpdateDataValidations` changes a rule's criteria and messages in place and keeps its range:

```csharp
sheet.UpdateDataValidations("E2:E500", rule => {
    rule.Formula1 = "Lists!$A$2:$A$40";   // a list on another sheet
    rule.ErrorTitle = "Cost centre";
});
```

```csharp
using var document = ExcelDocument.Load("input.xlsx");
var sheet = document["Data"];

sheet.Range("C2:C100").Validation().List("New", "Processed", "Hold");
sheet.Range("D2:D100").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, errorMessage: "Use 1 through 10");

List<RowModel> rows = sheet.RowsAs<RowModel>("A1:C100").ToList();

// Omitting the range maps the populated worksheet range.
List<RowModel> populatedRows = sheet.RowsAs<RowModel>().ToList();

// For NativeAOT or explicit column control, use the same mapper shape as CSV.
List<RowModel> mappedRows = sheet.RowsAs<RowModel>(map => map
    .FromColumn<string>("Name", static (row, value) => { row.Name = value; return row; })
    .FromColumn<string>("Status", static (row, value) => { row.Status = value; return row; }))
    .ToList();

// Positional records bind their public constructor through the same column mapping.
List<ImmutableRow> immutableRows = sheet.RowsAs<ImmutableRow>().ToList();

// A named table reads its own data rows, without headers or totals.
List<ImmutableRow> tableRows = sheet.Table("Sales").RowsAs<ImmutableRow>().ToList();

// Use a factory when construction needs additional application logic.
List<ImmutableRow> customRows = sheet.RowsAs(factory: row => new ImmutableRow(
    row.GetString(row.GetOrdinal("Name")),
    row.GetString(row.GetOrdinal("Status"))))
    .ToList();

public sealed class RowModel {
    public string Name { get; set; } = "";
    public string Status { get; set; } = "";
}

public sealed record ImmutableRow(string Name, string Status);
```

The loaded `ExcelDocument` also exposes automatic, configured and factory
mapping through the same `OfficeIMO.Data` reader contract. Select the sheet and
range with `ExcelReaderOptions`:

```csharp
using OfficeIMO.Data;
using OfficeIMO.Excel;

var readOptions = new ExcelReaderOptions {
    SheetName = "Data",
    A1Range = "A1:C100"
};
List<RowModel> automatic = document.RowsAs<RowModel>(
    options: readOptions, cancellationToken: cancellationToken).ToList();
List<RowModel> configured = document.RowsAs<RowModel>(map => map
    .FromColumn<string>("Name", static (row, value) => { row.Name = value; return row; })
    .FromColumn<string>("Status", static (row, value) => { row.Status = value; return row; }),
    options: readOptions, cancellationToken: cancellationToken).ToList();
List<ImmutableRow> constructed = document.RowsAs(factory: row => new ImmutableRow(
    row.GetString(row.GetOrdinal("Name")),
    row.GetString(row.GetOrdinal("Status"))),
    options: readOptions, cancellationToken: cancellationToken).ToList();

RowModel[] parallel = document.RowsAsParallel<RowModel>(
    parallelOptions: new ParallelRowMappingOptions { MaxDegreeOfParallelism = 4 },
    options: readOptions, cancellationToken: cancellationToken).ToArray();
```

All three mapping shapes have ordered parallel overloads. Their argument order
is `parallelOptions`, format `options`, then `cancellationToken`, after the
configure callback or factory when supplied. The same document-level shape is
available on `CsvDocument` with `CsvLoadOptions`.

### Charts and dashboard recipes

New workbooks use `OfficeTheme.Default` (Modern): Aptos text and the shared accent
palette. New charts use its axis and title fonts, light gridlines, line widths
and bar spacing. `ResetWorkbookTheme()` reapplies the default workbook theme;
loading a workbook retains its existing theme and styles.

Line series supplied through `OfficeChartData` use the theme's marker defaults
unless visibility or point styling is explicit. Modern shows markers only for
fewer than three points. Data-only updates preserve existing native marker styles.
Chart placement, marker sizes, font sizes and line widths use `OfficeLength`, as do
print margins and header/footer image sizes. For example:

Use the shared chart contract for typed rows, selectors or `nameof` columns.
`OfficeChartOptions` controls the title and physical size. Use `ExcelChartOptions`
when the chart also needs a worksheet row and column; these anchors are one-based.
`AddChart` also takes an A1 range or table name, or `ExcelChartDataRange.From` with one
`ExcelChartSeriesRange` per series when each series has its own ranges, as scatter and bubble
charts usually do. Set
`ExcelChartOptions.PivotTableName` to make the chart the pivot chart of a pivot table on the sheet.

```csharp
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.Excel;

var trend = new[] { new RevenueTrend("First", 12.5m), new RevenueTrend("Next", 19.75m) };
ExcelChart trendChart = sheet.AddChart(OfficeChartType.ColumnClustered, OfficeChartData.From(trend,
    nameof(RevenueTrend.Week), nameof(RevenueTrend.Revenue)), new ExcelChartOptions {
        Title = "Weekly revenue", Row = 2, Column = 5,
        Width = OfficeLength.Centimeters(16), Height = OfficeLength.Centimeters(9)
    });

record RevenueTrend(string Week, decimal Revenue);
```

```csharp
sheet.PageSetup.Margins(OfficeLength.Inches(0.7), OfficeLength.Inches(0.7),
    OfficeLength.Inches(0.75), OfficeLength.Inches(0.75));
ExcelChart styledChart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B5", new ExcelChartOptions {
    Title = "Revenue", Column = 5, Width = OfficeLength.Centimeters(16), Height = OfficeLength.Centimeters(9)
});
styledChart.TitleTextStyle(fontSize: OfficeLength.Points(12), color: OfficeColor.Text)
    .ValueAxisGridlines(lineColor: OfficeColor.Accent1, lineWidth: OfficeLength.Points(0.5));
```

Omitted chart sizes retain each operation's defaults; omitted header/footer margins
are 0.3 inches. Geometry snapshots expose physical sizes and offsets without a
pixel round trip. Raster export budgets and output pixel counts stay numeric;
chart scales, angles, percentages and worksheet indexes keep their native meaning.


Combination-chart snapshots retain secondary value-axis bounds, tick units and number formats
independently of the primary axis. Configure them with `SetValueAxisScale(...,
axisGroup: OfficeChartAxisGroup.Secondary)` and `SetValueAxisNumberFormat("0%", false,
OfficeChartAxisGroup.Secondary)`; managed chart images use the same independent scale.
`SetSecondaryValueAxis(new OfficeChartValueAxisLayout(...).WithTitle("Margin"))` configures
these settings together, including optional `majorTickMark` and `minorTickMark` appearance.
Snapshots reject malformed secondary numeric settings and secondary logarithmic or reversed
scales, display units, and explicit numeric crossing values.

Managed chart images take source-linked number formats from the referenced worksheet
cells. For example, percentage cells formatted as `0%` produce percentage axis labels
with no decimal places. A value axis uses the format of the first cell of its first
series, and category names and data labels each use the format of their own cell. An
explicitly unlinked axis keeps the format supplied to `SetValueAxisNumberFormat`.
Unresolved references and sources beyond the format-resolution work bounds report
`ChartAxisNumberFormatApproximation` and use the formats stored with the chart.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Reports;

using var document = ExcelDocument.Create("dashboard.xlsx");
var sheet = document.AddSheet("Summary");

sheet.Cell(1, 1).Value("Quarter");
sheet.Cell(1, 2).Value("Revenue");
sheet.Cell(2, 1).Value("Q1");
sheet.Cell(2, 2).Value(10);
sheet.Cell(3, 1).Value("Q2");
sheet.Cell(3, 2).Value(18);
sheet.Cell(4, 1).Value("Q3");
sheet.Cell(4, 2).Value(24);
sheet.Cell(5, 1).Value("Q4");
sheet.Cell(5, 2).Value(30);

sheet.AddTable("A1:B5", hasHeaderRow: true, name: "RevenueTable", style: ExcelTableStyle.TableStyleMedium2);
sheet.AddDashboardChart(new ExcelDashboardChartOptions {
    Preset = ExcelDashboardChartPreset.Trend, Range = "A1:B5", Row = 1, Column = 5, Title = "Revenue trend",
    Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(320)
});

sheet.AddChart(OfficeChartType.Histogram,
    new OfficeChartData(new[] { "Durations" }, new[] { new OfficeSeries("Minutes", new[] { 8d, 10d, 10d, 12d, 15d, 18d }) }),
    new ExcelChartOptions { Row = 18, UseClassicChart = true, Histogram = { BinCount = 3 } });
sheet.AddChart(OfficeChartType.Funnel,
    new OfficeChartData(new[] { "Qualified", "Proposal", "Won" }, new[] { new OfficeSeries("Deals", new[] { 42d, 18d, 7d }) }),
    new ExcelChartOptions { Row = 18, Column = 10, Title = "Pipeline" });

document.Save();
```

Funnel, waterfall, histogram, Pareto, box-and-whisker, treemap and sunburst charts are written in the Excel 2016 chart
format, which earlier versions of Excel don't show. `ExcelSheet.Charts` lists them with the other charts and
`ExcelChart.IsExcel2016Chart` tells them apart. They support the name, placement, title, data, accessibility and `Remove`
members; the series, axis, label and style members of classic charts throw `NotSupportedException`. `UpdateData` is
available only when the chart's formulas resolve to OfficeIMO's owned hidden chart-data sheet; visible imported business
data is never claimed as writable chart storage.

Mark the columns of a waterfall chart that are totals with their zero-based positions. The same property works in Word and
PowerPoint:

```csharp
sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "Sales", "Costs", "End" }, new[] {
    new OfficeSeries("Profit", new[] { 120d, 45d, -30d, 135d }) { Totals = new[] { 0, 3 } }
}));
```

Set `ExcelChartOptions.UseClassicChart` to calculate histogram, Pareto, funnel and waterfall charts from one series of
in-memory values and write them as classic charts that every version of Excel can edit and the PDF, HTML and image
exports draw. A histogram counts the series values and ignores the categories. Their settings are on `ExcelChartOptions`:
`Histogram.BinCount` or `BinWidth`, `Funnel.SortDescending`, and `Waterfall.IncludeTotal` and `TotalLabel`. Use `ExcelFormatCapabilityReport.Current.ToMarkdown()` when a workflow must choose between XLSX, XLS, and XLSB targets.

### Individual chart point styles

Shared chart authoring accepts `OfficeSeries.PointStyles`; existing native charts
can be edited with `chart.SetDataPointStyle(seriesIndex, pointIndex, style)`. Solid fills,
explicit no-fill, outlines, and seven hatch patterns remain editable in Excel and survive
save/reopen. A null style clears the point's fill and outline overrides.

Snapshots, managed image export, and PDF export carry these styles through the shared
renderer. Pie and doughnut legend swatches follow their slice appearance. Static area charts
retain their series fill and report unsupported per-point appearance. See the
[shared style example](officeimo.core-guide.md#style-individual-chart-points).

### Error bars

`chart.SetSeriesErrorBars` adds or replaces a series' error bars next to its trendline. Bars
can be fixed, a percentage, standard deviations, the standard error, or custom amounts read
from worksheet ranges, with both, plus or minus sides, end caps and a line colour and width:

```csharp
chart.SetSeriesErrorBars("Latency", new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom,
    plusReference: "C2:C8", minusReference: "D2:D8", color: OfficeColor.Parse("7F7F7F")));
```

Bar, column, line, area, scatter and bubble series take error bars. Scatter and bubble series
keep one set per direction (`OfficeChartErrorBarDirection.X` and `Y`); the other types have
value-axis bars only. `GetSeriesErrorBars` reads them back as stored, including range formulas
and cached amounts, and setting `null` removes them.

### Chart sheets

Set `ExcelChartOptions.ChartSheetName` on any `AddChart` call that returns an `ExcelChart` to
put the chart on its own chart sheet instead of the worksheet. An empty name picks Excel's next
`ChartN` name. The returned chart edits like any other, and its `ChartSheet` names the sheet:

```csharp
ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B13",
    new ExcelChartOptions { ChartSheetName = "Revenue chart", Title = "Revenue" });
```

`document.ChartSheets` lists chart sheets, including loaded ones, and
`ExcelChartSheet.Remove()` deletes one with its drawing, chart and sheet-scoped names.
Chart sheets are not worksheets, so `document.Sheets` leaves them out.

### Pie and doughnut geometry

Use `chart.RadialLayout(new OfficeChartRadialLayout(90, 70))` on an existing native
two-dimensional pie or doughnut chart. Rotation runs clockwise from the top (0–360 degrees);
the doughnut hole is an inner-to-outer diameter percentage (10–90). `chart.RadialLayout`
reads the native settings. Save/reopen, data updates, snapshots, managed chart images and
workbook PDF exports and semantic HTML round trips preserve them.
For an individual pie or doughnut slice, `chart.SetDataPointExplosion(seriesIndex, pointIndex, percent)`
sets an outward offset from 0 to 400 percent without replacing the chart. Pass zero to explicitly
remove that slice's offset, or null to restore an inherited series offset.

### Pivot tables and pivot-backed charts

```csharp
using OfficeIMO.Excel;
using System.Linq;

using var document = ExcelDocument.Create("pivot-report.xlsx");
var sheet = document.AddSheet("Sales");

sheet.Cell(1, 1).Value("Region");
sheet.Cell(1, 2).Value("Product");
sheet.Cell(1, 3).Value("Quarter");
sheet.Cell(1, 4).Value("Revenue");
sheet.Cell(2, 1).Value("EMEA");
sheet.Cell(2, 2).Value("Alpha");
sheet.Cell(2, 3).Value("Q1");
sheet.Cell(2, 4).Value(125000);
sheet.Cell(3, 1).Value("EMEA");
sheet.Cell(3, 2).Value("Beta");
sheet.Cell(3, 3).Value("Q1");
sheet.Cell(3, 4).Value(94000);
sheet.Cell(4, 1).Value("APAC");
sheet.Cell(4, 2).Value("Alpha");
sheet.Cell(4, 3).Value("Q2");
sheet.Cell(4, 4).Value(141000);
sheet.AddTable("A1:D4", hasHeaderRow: true, name: "SalesTable", style: ExcelTableStyle.TableStyleMedium4);

sheet.AddPivotTable("A1:D4", "F2", new ExcelPivotTableOptions {
    Name = "SalesPivot",
    RowFields = ["Region"],
    ColumnFields = ["Quarter"],
    PageFields = ["Product"],
    DataFields = [new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total revenue", numberFormat: "#,##0")],
    Layout = ExcelPivotLayout.Tabular,
    PivotStyleName = "PivotStyleMedium9",
    RowHeaderCaption = "Region",
    ColumnHeaderCaption = "Quarter",
    GrandTotalCaption = "Total"
});

sheet.Cell(5, 1).Value("APAC");
sheet.Cell(5, 2).Value("Beta");
sheet.Cell(5, 3).Value("Q2");
sheet.Cell(5, 4).Value(87000);
sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:D5");
document.AddSlicer(
    "SalesPivot",
    "Region",
    sheet.Name,
    new ExcelSlicerViewOptions { Name = "RegionFilter", Row = 12, Column = 8 });

var pivot = sheet.GetPivotTables().Single(p => p.Name == "SalesPivot");
Console.WriteLine($"{pivot.Name}: {string.Join(", ", pivot.RowFields)}");

sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "SalesTable", new ExcelChartOptions {
    Title = "Revenue by region", Row = 12, Column = 1, PivotTableName = "SalesPivot"
});

document.Save();
```

Pivot support covers source-range pivots, row/column/page/data fields, styles, layouts, filters, calculated fields, grouping metadata, shared-cache-aware source updates, refresh-on-open, and readback. `AddSlicer` authors native slicer caches, worksheet views, and drawing anchors for supported pivot fields; given an Excel table name instead, it adds a slicer that filters that table column (`document.AddSlicer("Sales", "Region", "Dashboard")`). `AddPivotTimeline` does the same for date-only fields. Compatible views reuse shared caches; removing the last view can prune its cache. Unsupported imported siblings remain preserved.

Read an existing saved pivot value with `GetPivotData`. The lookup uses the pivot's
saved output cells and axis metadata; changing source cells does not refresh it.

```csharp
using var document = ExcelDocument.Load("saved-sales-pivot.xlsx");
var sheet = document.GetSheet("Summary");
ExcelCellData value = sheet.GetPivotData("SalesPivot", "Revenue",
    new Dictionary<string, object?> { ["Region"] = "North" });
```

The lightweight evaluator also supports `GETPIVOTDATA("Revenue",Summary!A1,"Region","North")`.
Both paths support saved hierarchies with multiple row and column
fields, selected page items, multiple measures, default subtotals, and text, numeric, Boolean, date, error or blank
item keys. Numeric range groups and Years/Months or Years/Quarters/Months date hierarchies on row or column axes use their displayed
group labels as criteria. A numeric criterion equal to a group's lower bound also selects that group; other raw source
numbers do not. Months, quarters and years can also be given by number, as Excel writes them (`"Months",3`),
including in a grouped page field. A year criterion accepts its displayed text
or an integer year. Lookup follows saved tabular, compact and outline views, including
subtotals displayed at the top and collapsed groups. A partial selection uses its displayed subtotal, or a single matching
leaf when no subtotal is displayed. Ambiguous matches and unknown items, fields
or measures return typed errors; a blank intersection of existing items returns
zero. Lookup accepts at most 256 source fields, measures and criteria, one Values
pseudo-field across the axes, 100,000 shared keys per field, 100,001 axis/field
items (including totals or default items), and one million output cells. Each
axis also has a one-million budget for field visits and indexed criterion items.
Other grouped profiles and views without saved axis items remain
unsupported. The public method throws `NotSupportedException` for those profiles;
formula recalculation leaves them unsupported. `AddPivotTable` authors metadata
and refresh-on-open settings; it does not populate an output view for lookup.
Excel fills the pivot table when it opens the workbook for editing. In Protected
View its cells stay empty, unless you call `MaterializePivotTable` before saving.

For date items, use a `DateTime` or a numeric serial in the workbook's date system.
Use serial `60` (or its time fraction) to select Excel's fictitious February 29,
1900; a .NET `DateTime` cannot represent that date. Pivot-cache date items retain
Excel's separate OLE Automation encoding, including early-1900 values.
When a mixed field contains both a date and a number with the same serial,
lookup selects the date item, as Excel does.
To select an error item through the public API, pass
`new ExcelCellData(ExcelCellDataKind.Error, "#DIV/0!")` as the criterion value.
The string `"#DIV/0!"` selects a text item with that spelling. An error-valued
formula argument propagates its error through formula calculation.

Call `MaterializePivotTable` to generate an output view without an Office refresh:

```csharp
ExcelPivotMaterializationResult result = sheet.MaterializePivotTable("SalesPivot");
Console.WriteLine(result.OutputRange);
```

For a typed `OrderDate` column, build and populate a year/month view in the same workbook:

```csharp
sheet.AddPivotTable("A1:B6", "D4", new ExcelPivotTableOptions {
    Name = "SalesByMonth",
    RowFields = ["OrderDate"],
    DataFields = [new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Metric")],
    Groupings = [ExcelPivotGrouping.DateHierarchy("OrderDate", ExcelPivotGroupBy.Years, ExcelPivotGroupBy.Months)],
    Layout = ExcelPivotLayout.Tabular
});
sheet.MaterializePivotTable("SalesByMonth");
```

For a text `Product` column, create a named manual group in a derived field and
materialize the resulting two-level row view:

```csharp
sheet.AddPivotTable("A1:B6", "E4", new ExcelPivotTableOptions {
    Name = "SalesByProductGroup",
    RowFields = ["Product"],
    DataFields = [new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Metric")],
    Layout = ExcelPivotLayout.Tabular
});
sheet.AddPivotManualGrouping("SalesByProductGroup", "Product", "Product2",
    new Dictionary<string, string[]> { ["Fruit"] = new[] { "Apple", "Pear" } },
    hiddenGroupItems: new[] { "Carrot" });
sheet.MaterializePivotTable("SalesByProductGroup");
var fruit = sheet.GetPivotData("SalesByProductGroup", "Metric",
    new Dictionary<string, object?> { ["Product2"] = "Fruit" });
```

Pass multiple entries in the dictionary to add several named groups in one derived field.
Each source item can belong to only one group; ungrouped text items remain
individual entries. The source field must be on a row or column axis. Use the
pivot's actual name, which may differ from a requested duplicate name.

Materialization supports up to 256 ordinary measures with unique captions, all eleven aggregation modes,
and multiple fields on each axis, with at most 256 cache fields in total. Numeric range groups with explicit finite
bounds and intervals, including decimal intervals, are supported when each bound and interval is at most 9 × 10¹⁵
in magnitude and the range has at most 99,998 buckets.
Years/Months and Years/Quarters/Months date hierarchies and manual text groups with saved group labels are also supported on row and column axes. Hidden items on qualified manual, numeric, and date groups are applied to source records and saved views. Grouping on page fields is not.
Date hierarchies require typed date source values. The saved group labels are retained, including labels created under
a non-English Excel locale. Renamed item captions remain visible in the generated view; `GETPIVOTDATA`
accepts both the displayed caption and the original cache key for a renamed ordinary item.
It writes a tabular view in first-seen key order for ordinary fields, chronological
order for default-sorted date fields with native date filters, and group-label order for groups,
with selected page items, hidden row/column items, optional grand totals, typed values/errors, source cache
records and consistent axis metadata. It saves a copy of the source records in
the pivot cache and clears refresh-on-open. Source formulas must have saved
cached results; materialization does not calculate them.
When several pivot views share a cache, materializing any one of them regenerates
every view of that cache in one transaction. All views must qualify for
materialization and produce identical cache fields and records. The returned
`AffectedPivotTables` names the refreshed views; `OutputRange` remains the range
of the requested view.
Manual item filters retain their selected keys when source item order changes.
New source keys remain excluded from a manually filtered field unless its
`IncludeNewItemsInFilter` setting admits them. A filter that leaves no source
records is rejected before changing the saved view.
Materialization supports label equals, begins with, ends with, contains, and
their negations on ordinary row or column fields with text, Boolean, blank,
error, or numeric captions. Numeric captions use General, `#,##0`,
`#,##0.00`, `#,##0.000`, `0.0`, `0.00`, `0.000`, `0.0%`, `0.00%`, `$#,##0`,
`$#,##0.00`, or `#,##0.00;(#,##0.00)` pivot-field formatting; other numeric
formats and date captions remain unqualified. It also supports label
greater/less comparisons and inclusive between or exclusive not-between
ranges when every caption and criterion uses ASCII letters. Numeric label
ranges support signed integer captions in General, signed fixed two-decimal
captions in `0.00`, and nonnegative grouped integer captions in `#,##0`.
These use caption order rather than numeric magnitude; in the qualified Excel
workbooks, `2` precedes `-2`. Other text and numeric formats are rejected
because Excel's localized ordering or display format can select different
items. Qualified label comparisons use the current process culture, matching
Excel's locale-dependent ordering when run under the same locale. Distinct
numeric cache keys remain separate when the format gives them the same
displayed caption: a label filter can select both rows, while typed
numeric `GetPivotData` criteria still address each key.

Native fixed-date equals/not-equals, older/newer, inclusive-bound, between,
and not-between filters materialize on date-valued row or column fields.
By default they compare complete date-time values in either workbook date
system, so a midnight equality does not select a later time on the same day.
Call `WithWholeDay()`, for example
`ExcelPivotFilter.DateEquals("OrderDate", day).WithWholeDay()`, to include
every time on the selected date. The same modifier applies to the other
fixed-date predicates; it is saved in Excel's pivot-filter extension and
survives a workbook reload. `GetPivotTables()` exposes the setting through
each filter's `WholeDay` property. All-years
month and quarter selectors include matching dates from every year, including
time-bearing values. Relative today/yesterday/tomorrow, week, month, quarter,
year, and year-to-date filters use local calendar periods with half-open end
bounds; weeks begin on Sunday, as in the qualified Excel-produced workbooks.
The local date is captured once for every view sharing a cache. Pass
`referenceDate: new DateTime(2026, 9, 28)` to `MaterializePivotTable` for a
reproducible relative-date view; omitting it uses the current local date.
Default-sorted date items selected by these filters are
ordered chronologically in the saved cache and view. Views sharing that cache
retain their own saved manual item order. Blank source dates do not match,
including not-equals.

On a single ordinary axis field, materialization also supports value equals,
not equals, greater than, greater than or equal, less than, less than or
equal, inclusive between, exclusive not-between, and top/bottom count,
percent, and sum filters. Count filters include ties at the cutoff. Percent
and sum filters select by cumulative signed measure value, including the item
that crosses the threshold. Percent uses the current grand total; a zero
grand total retains all items. When a percent or sum cutoff splits equal
aggregates, materialization reports an unsupported item order rather than
writing a different filtered view. Zero and negative item aggregates are supported.
An item whose selected aggregate is an error does not enter a ranking with numeric
aggregates; Count and Count Numbers still rank their numeric results for
error-valued source cells. When every selected aggregate is one of Excel's seven
classic errors, top/bottom count filters rank by Excel error-code order and
include ties at the cutoff. All-error percent and sum ranking, newer error
values, and ranking with neither numeric nor qualified error aggregates remain
deferred.
With two ordinary row fields, no column field, and one measure,
materialization supports the same value comparisons and ranges on either
field and top/bottom count, percent, and sum on either field. The inner field's
aggregate is compared or ranked within each parent; the outer field uses its
aggregate across its children. Two column fields support the same comparisons,
ranges, and top/bottom count, percent, and sum filters on either field. With
one row and one column field, the same value comparisons, ranges,
and top/bottom count, percent, and sum filters can target either field. With
three row fields and one measure, Top 1, Top 2, and Bottom 1 count, numeric
greater-than, and numeric between filters on the innermost field are qualified
against Excel-produced views and `GETPIVOTDATA` results. With two row fields,
one column field, and one measure, numeric greater-than, numeric between, and
Top/Bottom 1 count on the inner row field, plus numeric greater-than and
Top/Bottom 1 count on the column field, are qualified against complete
Excel-produced views and lookups. Top 1 includes tied column items at the
cutoff, and the qualified inner-row Top 1 case retains tied siblings. Numeric
Top 1 ranking also excludes error-valued aggregate siblings on either qualified
axis. A saved inner-row Top 1 followed by column Bottom 1 is evaluated in that order; the
reverse filter order can select different cells, as in Excel. Other
three-or-more-field value rules remain outside this qualified profile. With
two row fields, one column field, and two Sum measures, an inner-row Top 1
filter can select either named measure. Excel-produced views and lookups qualify
both selections with Values before or after Channel on columns, or before Region,
between Region and Product, or after Product on rows. Use `ValuesPosition(0)` or
`ValuesPosition(1)` on the fluent pivot builder to place Values first or between
the two row fields. When Values precedes Product on rows, the Top 1 filter selects
items only for its named measure; the other measure keeps its full source rows. Other
multi-measure filter interactions remain outside this profile.
Signed and zero child aggregates, nonpositive outer-field totals, three siblings
per parent, mixed numeric/error ranking, and classic
all-error parent top/bottom count ranking have Excel-produced examples.
All-error parent percent/sum ranking and broader sign/error mixes still need
independent evidence.
Label and value filters can share that field. Value filters use the selected measure's aggregation
over current source rows; refreshed views reevaluate item membership. The
filter definition remains available for Excel refresh, and filtered items are
not converted into manually hidden items. Filter evaluation is bounded by the
source-cell work budget.
For multiple measures, the Values field appears on exactly one axis. Values-first,
intermediate and Values-last ordering are preserved, including views without real row or column
fields. `AddPivotTable` creates this field on columns by default, or on rows when
`dataOnRows` is true. Repeated native axis prefixes are expanded during saved-view lookup.
Regeneration expands collapsed groups and normalizes compact and outline layouts to
tabular output with subtotals below their children. Hidden subtotals stay hidden;
custom subtotal functions become automatic subtotals using each measure's aggregation.
Date labels receive date/time formatting when the destination has no date format.
Date subtotal captions use `yyyy-MM-dd HH:mm:ss`, including Excel's fictitious
February 29, 1900. Existing destination date formats are retained.

The operation rejects destination collisions with unrelated values, formulas,
source cells, other pivots, tables and merged ranges. It replaces a previous
materialized view and clears its stale tail while retaining existing cell styles.
Preparation and writing run under the workbook lock; the shared mutation owner
rolls back interrupted writes or invalid generated metadata. Use
`ExcelMutationPlanOptions` to lower source/output and rollback budgets. The source
and affected output are each capped at one million cells. The measure-input budget is
source records times measure count times the number of displayed input levels on each
axis: the leaf level plus enabled intermediate subtotals. Grand totals add at most
one level per axis, bounding actual aggregate updates at four times that budget.
For shared caches, source-cell visits, measure-input visits, and affected output
cells are each summed across views against the configured budget.
Fields and measures are capped at 256; distinct shared keys per field and observed
leaf aggregate states across measures are capped at 100,000. All aggregate states,
including subtotals and grand totals, must fit the output budget. Saved axis items,
including totals, are capped at 100,001. On each axis, the sum of saved field items
and shared keys must also fit the configured budget, so all generated criteria
combinations remain within the saved-lookup indexing limit.

Other date levels and layouts, custom non-text grouping, formatted date and broader numeric label filters,
localized label range ordering, explicit show-all empty item combinations, other label/value pivot filter types and broader multi-field value filtering,
calculated fields, incompatible shared-cache groupings, and associated interaction
caches still require additional materialization support. Imported definitions
remain available through the existing metadata and refresh-on-open APIs.

### Guarded query-backed tables

```csharp
using var document = ExcelDocument.Create("query-report.xlsx");
var sheet = document.AddSheet("Results");

var query = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
    ConnectionName = "SalesQuery",
    CommandText = "sales/current",
    WorksheetName = sheet.Name,
    StartCell = "B3",
    TableName = "SalesResults",
    ColumnNames = new[] { "Region", "Amount" }
});

ExcelQueryRefreshResult refresh = await document.RefreshQueryAsync(
    query.ConnectionName,
    applicationQueryHost,
    new ExcelQueryExecutionPolicy {
        AllowExecution = true,
        MaxRows = 100_000,
        MaxCells = 500_000
    },
    cancellationToken);
```

OfficeIMO stores the native connection, table, and query-table relationship chain but does not ship a database or network provider. The application-owned `IExcelQueryExecutionHost` interprets the opaque command and returns rows. OfficeIMO applies row, column, cell, and character budgets before a transactional table replacement. Commands loaded from imported workbooks require the separate `AllowImportedCommands` opt-in.

### Formula inspection and calculation policy

Numeric caches retain double precision. Numeric-to-text conversion uses fifteen significant digits. Numeric comparisons use the same significant-digit precision, and terminal near-zero addition/subtraction compensates for floating-point residue. Overflow produces typed `#NUM!` caches. Legacy text indexing counts UTF-16 units; results containing isolated surrogate units or XML control characters remain unevaluated for the spreadsheet application.

`RATE`, `IRR`, `XIRR` and `XNPV` calculate annuity rates and periodic or dated
cash flows. Cash-flow vectors accept worksheet ranges, names, simple structured
references and rectangular literal arrays. IRR ignores text, Booleans and blanks
in its series; XIRR retains blank cash-flow positions as zero. Dated functions
truncate date serials, use a 365-day year, and require dates no earlier than the
first date. XNPV requires a positive discount rate. RATE/IRR use at most 20
iterations per attempt and XIRR at most 100. An unsuccessful nondefault guess
gets one retry from 10%; non-convergence returns `#NUM!`. Guesses select
among possible roots, so a cash-flow schedule does not imply a unique rate.
Saved Microsoft Excel references cover successful rates, multiple roots,
negative returns, date fractions, input coercions and error results.

`IPMT` and `PPMT` calculate the interest and principal portions of a
constant-rate annuity payment, including beginning-of-period payments and
omitted optional future-value/payment-type arguments. For example,
`IPMT(0.1/12,1,36,8000)` calculates the first month's interest. These scalar
functions use the same `PMT`/`FV` owner; typed errors propagate through references
and `IFERROR`. The qualified rate domain is greater than -1, zero payment type
means end-of-period and nonzero means beginning-of-period, and the selected
period is between 1 and the positive period count.
Invalid qualified domains produce `#NUM!`; unsupported signatures and operands
retain their existing cached result rather than inventing a value.

Scalar calculation supports parentheses, unary signs, percentages, powers,
arithmetic precedence, text concatenation, comparisons, and expressions inside
supported function arguments. For example, `SUM(A1,2)*3` and
`IF(A1*2>10,"High","Low")` can be calculated without Excel. Errors such as
`#DIV/0!`, `#VALUE!`, and `#NUM!` propagate through these expressions. Syntax
and nested function evaluation are bounded to 128 levels; unsupported formulas
continue to be reported explicitly rather than calculated from stale caches.

`INT`, `MOD` and `SQRT` evaluate finite numeric scalar arguments, including
references and nested expressions. Boolean operands retain the existing 0/1
coercion. `INT` floors negative values; `MOD` uses the
divisor's sign. A negative square root produces `#NUM!`, a zero divisor produces
`#DIV/0!`, and a nonfinite result produces `#NUM!`. These errors replace old
numeric caches and propagate through arithmetic and error handlers. Invalid
argument counts, multi-cell scalar ranges and unsupported operand types remain
unevaluated.

`EXP`, `LN`, `LOG` and `LOG10` evaluate finite numeric scalar operands with
strict argument counts. `LOG` defaults to base 10 and also accepts an explicit
positive base. Nonpositive logarithm arguments or bases produce `#NUM!`; base 1
produces `#DIV/0!`, and exponential overflow produces `#NUM!`. Typed errors
propagate through references, arithmetic and `IFERROR`. Unsupported operands
and signatures remain unevaluated and preserve existing caches. Results use
floating-point math, so inverse functions need not return exact original values.

`SIGN`, `TRUNC`, `ROUNDUP` and `ROUNDDOWN` also use scalar arguments with
exact supported signatures. `TRUNC` defaults omitted digits to zero. Fractional digit arguments are truncated toward zero before applying the supported range of −15 through 15.
Directional rounding uses the same decimal normalization as `ROUND`, so exact
decimal boundaries such as `TRUNC(0.29,2)` and `ROUNDUP(0.07,2)` stay unchanged.
Large integral values avoid unnecessary scaling, and nonfinite results produce
`#NUM!` instead of invalid numeric caches. All operands, including supported
digit bounds, qualify before an argument error is propagated.

`COMBIN` evaluates two finite scalar operands with a nonnegative item count up to
2^53−1, truncating fractions. Negative inputs, a chosen count larger than the item
count, and results beyond the numeric range return `#NUM!`. Integer arithmetic
avoids factorial overflow and accumulated rounding; large finite results use the
workbook’s floating-point representation. Evaluation takes at most 1,023 steps.
Unsupported signatures, ranges, text and larger item counts retain existing caches.

`GCD` and `LCM` accept one to 255 arguments: finite numeric values, invariant
numeric text, and cell or range references. Fractions truncate toward zero. Blank direct cell arguments are ignored;
if every direct argument is blank, the result is `#VALUE!`. Blank positions inside
a range contribute zero.
Negative operands produce `#NUM!`, while Boolean and nonnumeric text produce
`#VALUE!`. Typed errors propagate. Operands outside ±(2^53−1), unsupported
expressions and resource-limit failures retain existing caches, including inside
error handlers. `LCM` returns `#NUM!` when its nonzero result exceeds 2^53−1;
a zero anywhere in the arguments returns zero even if an intermediate product
would exceed that bound. [Native Numbers and fresh Excel results](../Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/numbers-integer-functions-v14.5.json)
qualify the recorded cases; Numbers reconstruction has its own narrower contract.
The [blank-reference qualification](../Docs/Compatibility/iwork-numbers-blank-reference-native-aot-macos-arm64-2026-10-11.json)
also records native fill/save/clear results and saved error caches for all-blank direct arguments.

`FACT` evaluates one finite scalar, truncating nonnegative fractions before
multiplication. Zero returns one. Negative inputs and values at least 171 produce
`#NUM!`; at most 169 multiplications are needed for a finite result. Large
factorials use floating-point arithmetic. Typed errors propagate, while
unsupported operands and signatures preserve existing caches.

`EVEN` and `ODD` round one finite scalar away from zero to the nearest integer
of the requested parity. `EVEN(0)` is zero and `ODD(0)` is one. Typed errors
propagate; unsupported operands and argument counts retain existing caches.
`ODD` retains its cache when the result would exceed ±(2^53−1), because larger
odd integers cannot be represented exactly by the evaluator's numeric type.
`EVEN` supports larger finite values that are already even binary64 integers.

`CEILING` and `FLOOR` require two scalar operands and treat explicit omitted
operands as zero. Negative numbers with negative significance round away from
zero for `CEILING` and toward zero for `FLOOR`; positive significance rounds
negative numbers toward positive and negative infinity, respectively. Positive
numbers with negative significance produce `#NUM!`. Zero numbers return zero;
zero significance returns zero for `CEILING` and `#DIV/0!` for nonzero `FLOOR`.
Decimal normalization preserves exact multiples such as `CEILING(0.07,0.01)`.
Remainder-based calculation avoids quotient overflow for finite rounded results;
nonfinite results produce `#NUM!`. Typed errors propagate, while unsupported
operands, ranges and argument counts preserve existing caches. The `.MATH`
variants retain their separate direction and mode contracts.

`OFFSET` resolves a single-cell value or a rectangular reference argument for
functions such as `SUM`, within worksheet bounds and 32 reference levels.
Given a list of positions, `OFFSET` and `INDIRECT` return one reference for each,
which `SUBTOTAL`, `N`, `T`, `COUNTIF`, `SUMIF` and the related functions calculate
separately. `SUM(OFFSET(A1,{0;1},0))` hands such a list to a function that can't
take one and stays uncalculated. `INDEX` with lists of rows and columns returns
every element. `@` is stored as Excel stores it and takes the cell in the
formula's own row or column.
A defined name follows Excel's rule for relative references: `Data!$A1` in a name
means column A of the row whose formula uses it, so write `$` in names that
always refer to the same cells.
`PROB` evaluates finite numeric vectors;
mixed text, Boolean and blank vector coercion remains unsupported. Probabilities
must lie between zero and one and sum to one within `1e-12` rounding tolerance.
`RANDBETWEEN` accepts finite bounds from `-9007199254740991` to
`9007199254740991` (the consecutive exact integer range through ±(2^53−1)). It rounds the lower
bound up and the upper bound down, then draws a fresh integer from that inclusive interval
on each calculation pass; dependent formulas reuse that pass's cell cache. Reversed bounds
produce `#NUM!`. Intervals containing no integer and bounds outside that range retain their
producer cache without local evaluation. Inspection reports direct references; dynamic `OFFSET` targets are
resolved during calculation and its runtime dependency guards apply. Invalid
reference errors propagate through reference consumers and error handlers.
Unsupported inputs and resource limits remain unevaluated inside `IFERROR`,
`IFNA` and error predicates, preserving existing caches. Completed supported
lookup searches return typed `#N/A` when no match exists.

`INDEX`, `VLOOKUP`, `HLOOKUP`, `MATCH`, `XMATCH` and `XLOOKUP` preserve typed
errors in supported position and mode arguments. For example,
`IFERROR(INDEX(Products!B2:B200,MATCH(A2,Products!A2:A200,0)),"Unknown")`
returns `Unknown` for a missing product, and dependent `COUNTIFS`/`SUMIFS`
formulas can use that result. `IFNA` catches only `#N/A`; `IFERROR` catches any
evaluated error and preserves the fallback's number, text or Boolean type.
Out-of-range positive lookup positions return `#REF!`; negative `INDEX`
positions and nonpositive `VLOOKUP`/`HLOOKUP` positions return `#VALUE!`.
A selected blank cell caches zero when used as a formula cell's result. Nested
`INDEX`, `OFFSET` and range-backed `XLOOKUP` results retain their blank type for
`ISBLANK`, empty-text comparisons, concatenation and range aggregates. Scalar
numeric arguments and criteria coerce the reference to zero; fixed and dynamic
array output cells also cache numeric zero. Row, column and area positions accept
numeric text and Boolean values and truncate positive fractions. Invalid text
positions return `#VALUE!`; discrete match/search modes retain their own
supported values. Lookup keys preserve the distinction between numbers,
numeric-looking text and Booleans.
An empty referenced lookup key uses numeric zero in `MATCH`, `VLOOKUP` and
`HLOOKUP`. `XMATCH` and `XLOOKUP` retain a blank key and match blank source
cells separately from numeric zero and empty text. Boolean keys keep their type.
Linear searches skip error-valued source keys; an error in the lookup argument
or selected return cell remains a typed error.

| Family | Calculation contract |
| --- | --- |
| `VLOOKUP`, `HLOOKUP` | Exact search with `FALSE`; approximate search with `TRUE` or an omitted fourth argument over ascending keys. An explicitly empty fourth argument means exact search. Approximate searches select the last duplicate at the matching boundary; over unsorted keys they halve the range and select the same position as Excel. |
| `MATCH` | Exact mode `0`, ascending approximate mode `1` (the default), and descending approximate mode `-1`. An explicitly empty match argument means exact search. |
| `XMATCH`, `XLOOKUP` | Exact, next smaller, next larger and wildcard match modes; forward/reverse linear search and ascending/descending binary search. Binary search resolves visited cells without first materializing the lookup and return arrays. Its inputs must be sorted in the requested direction. Exact binary matches select the first duplicate in ascending order and the last physical duplicate in descending order. |
| Wildcards | Exact legacy lookup modes and modern match mode `2` recognize `*`, `?` and tilde escapes. Modern exact mode `0` treats these characters literally. |
| Array inputs/results | Ranges, rectangular literal arrays and supported generated arrays can supply lookup inputs. `XLOOKUP` can select an entire matching row or column from a wider return array. |

Ordered text search ignores ASCII case and follows Excel's sort order: spaces and
punctuation come before letters, and so do digits. Searches that have to order a
digit against punctuation, or text with a hyphen, an apostrophe or characters
outside ASCII, remain unevaluated because that order depends on the locale.
Exact and wildcard searches do not require sorting.
Wildcard matching uses linear search; combining wildcard match mode with binary
search returns typed `#VALUE!`.
Invalid shapes return typed errors; unsupported signatures and resource limits
remain unevaluated inside error handlers.

`INDEX` zero selectors return an entire row, column or rectangle. Reference
results compose with range consumers, for example `SUM(INDEX(A1:C20,0,2))`,
`ROWS(INDEX(A1:C20,0,2))` and nested INDEX calls. The reference form also accepts
a selected area, for example `SUM(INDEX((A1:A2,A4:A6),0,1,2))`. References also
combine with the range, intersection and union operators, for example
`SUM(INDEX(A1:A9,2):INDEX(A1:A9,5))`. A scalar selection
from a whole-column or whole-row reference resolves only its selected cell.
For a multi-cell worksheet result, author an explicit fixed range with
`SetArrayFormula(...)` or a dynamic anchor with `SetDynamicArrayFormula(...)`;
the existing shape, spill-blocker and dependency rules apply.
Omitting the column argument for a two-dimensional range returns `#REF!`;
an explicitly empty column selects the whole row. A two-dimensional literal
array with an omitted column also selects the whole row.

Error-valued conditions and selectors also propagate through `IF`, `IFS`,
`SWITCH` and `CHOOSE`. Text helpers preserve operand errors instead of treating
their codes as text. `SUMPRODUCT` treats blank, text and Boolean array elements
as zero and preserves typed errors. A single blank argument, including a named
scalar expression, returns `#VALUE!`;
arrays must have the same row and column counts, with mismatches returning
`#VALUE!`. Unresolved formula inputs remain unevaluated. `TEXTBEFORE`/`TEXTAFTER` evaluate
an explicit fallback only when needed.
`IF` permits an omitted false branch, which returns Boolean `FALSE`; explicitly
empty selected `IF` or `CHOOSE` arguments return numeric zero. `IF`, `IFS`,
`SWITCH` and `CHOOSE` retain a selected reference for its consumer. `IFERROR`,
`IFNA`, `VLOOKUP` and `HLOOKUP` return a value: a selected blank still gives
`TRUE` to `ISBLANK` and empty text to concatenation, but `COUNT` includes it
as zero. A blank reference selected by `INDEX`, `OFFSET` or `XLOOKUP` is
skipped by `COUNT`. Both forms cache numeric zero as a cell result.

The [native Excel lookup corpus](../Sources/OfficeIMO.TestAssets/Documents/ExcelFormulaCorpus/lookup-conformance.provenance.json)
qualifies 223 formulas, 247 typed result cells and 12 spill ranges after
save/reopen. Normal regression tests calculate fresh uncached inputs and compare
them with the independent Excel results. Regenerate the reference with
`pwsh -STA -File Build/Verification/New-ExcelFormulaConformanceOracle.ps1 -LookupExpansion`
on Windows with desktop Excel installed; Excel is used only to regenerate this fixture.

`XLOOKUP` retains empty optional argument positions: an empty fallback uses
`#N/A`, an empty match mode uses exact matching, and an empty search mode scans
from the first item. The [saved Excel reference](../Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/excel-xlookup-optional-v16.113.3.json)
records no-match, explicit-fallback and reverse-search cases. Conditional
aggregates resolve unquoted criteria as formula arguments; unsupported criterion
expressions preserve existing caches. Quoted criteria remain literal text.

Named references resolve to A1 ranges, numeric/text/Boolean/error constants,
supported scalar and array expressions, and reference-valued `INDEX`/`OFFSET`
calls. Aliases and worksheet-local scope are retained. Cyclic definitions,
unsupported expressions and expansion limits remain unevaluated; they do not
prevent independent cells from calculating. Each calculation observes later
input and definition edits.
Adding, replacing or removing a name marks existing formula caches dirty until
recalculation, including after saving and reopening the workbook.

Use `SetNamedFormula(...)` for an expression; `SetNamedRange(...)` retains its A1
range validation. Both document and worksheet setters replace the matching name
in the selected scope. For example:

```csharp
using var document = ExcelDocument.Create();
var data = document.AddSheet("Data");
data.Cell(2, 2).Value(100d);
data.Cell(3, 2).Value(150d);
document.SetNamedFormula("NetTotal", "SUM(Data!$B$2:$B$3)*0.8", save: false);
data.SetNamedFormula("TaxRate", "0.2", save: false);
data.Cell(5, 2).Formula("NetTotal*(1+TaxRate)");
data.SetDynamicArrayFormula("D2", "INDEX(B2:B3,0)");
document.Calculate(); // B5 = 240; D2:D3 = 100, 150.
```

`ISNUMBER` distinguishes numbers from Boolean values; `ISLOGICAL` and `NA`
support typed guards and error fallbacks. `SEARCH` and text criteria recognize
`*`, `?`, and tilde escapes. `ROUND` handles decimal midpoints away from zero.
`TEXT` formats values as `GetFormattedText` does, with English month and day names. This
covers elapsed time such as `[h]:mm`, 12-hour clocks, fractions, conditions and sections.
Locale prefixes such as `[$-409]` and `[$-en-US]` are accepted.
`YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `WEEKDAY`, `WEEKNUM`, `ISOWEEKNUM`, `EDATE`, `EOMONTH`
and `DAYS` return `#NUM!` for a serial number below zero or after the year 9999.

`IFS`, `SWITCH`, `REPLACE` and the date, financial, distribution and engineering
functions calculate every element of an array argument, as in
`NORM.S.INV(A1:A9)` or `NETWORKDAYS.INTL(A1,B1,{1,11})`. Functions that came from
an add-in, such as `EDATE`, `EOMONTH`, `WEEKNUM`, `YEARFRAC`, `WORKDAY`,
`NETWORKDAYS`, `CONVERT`, `EFFECT`, `QUOTIENT`, the bond, coupon and number base
functions and the `IM` functions, return `#VALUE!` for a range of several cells, as in
Excel; `EDATE(A1:A9+0,1)` calculates every cell. `BASE`, `DECIMAL` and `COMBINA` take
every cell of a range. An array formula keeps its stored value when such a range stands
beside an array, as in `QUOTIENT(A1:A3,{2;3;4})`.

`INDEX` with a list of rows and column 0 gives the first value of each row in an array
formula, and `SUM`, `ROWS`, `COLUMNS` and `N` around it calculate each row on its own:
`SUM(INDEX(A1:C9,{1;3},0))` gives two sums. An ordinary formula reads the first position.
Other aggregates over such a list, and `SUM` over a list from a calculated single row or
column, as in `SUM(INDEX(SORT(A1:A9),{1;2}))`, keep the stored value.
`LAMBDA` takes optional parameters, as in `LAMBDA(a,[b],...)`, and the functions
that call a lambda also take a function name, as in `BYROW(A1:C9,SUM)`.

When a loaded workbook is changed and a result rests on a formula that can't be
calculated here, the saved file asks Excel to recalculate when it opens.
Other workbooks keep their calculation settings.

Array calculation uses the range owned by `SetArrayFormula`, or the existing
array reference in an imported workbook. A fixed range must match the result
shape:

```csharp
using var document = ExcelDocument.Create("array-report.xlsx");
var sheet = document.AddSheet("Results");
sheet.SetArrayFormula("G2:H4", "SEQUENCE(3,2,10,-2)");
document.Calculate();
document.Save();
```

A direct call such as `sheet.Cell(2, 7).Formula("SEQUENCE(A1,2)")` creates a dynamic anchor. This also applies to `UNIQUE`, `SORT`, `SORTBY`, `FILTER`, `RANDARRAY` and other array-producing functions. So does a calculation with their result, such as `UNIQUE(A1:A5)*2` or `IF(E1,SORT(A1:A5),0)`, and a call of a `LAMBDA` saved as a name, such as `AddTax(A2)`, when the name is defined before the formula is set. A function that takes the whole array and returns one value, as in `SUM(UNIQUE(A1:A5))`, stays an ordinary formula, as in Excel.

Array formulas calculate every element of a range inside functions that return one value,
for example `SUM(IF(A1:A5>2,A1:A5))`, `SUM(LEN(C1:C5))` and `SUM(COUNTIF(C1:C5,E1:E2))`.
Write them with `SetArrayFormula` or `SetDynamicArrayFormula`. In an ordinary formula Excel
takes one cell where a function or operator expects one value: `SUM(LEN(C1:C5))` in row 2
measures `C2`, and a formula outside rows 1 to 5 gives `#VALUE!`. `Calculate` follows the same
rule, also inside `LET` and `LAMBDA`: `SUM(LET(x,A1:A5,x*2))` doubles one cell, which Excel shows
as `@x*2`. A `LAMBDA` saved as a name calculates every element. `SUMPRODUCT((C1:C5="apple")*A1:A5)` and the other functions that take arrays, such as
`MMULT`, `FREQUENCY`, `CORREL` and `LOOKUP`, calculate every element in an ordinary formula
too. An `IF` in between still tests one cell and hands on the whole branch it selects, so
`SUMPRODUCT(IF(A1:A5>2,A1:A5))` in row 3 adds all five cells. Ordinary formulas whose result
depends on finer rules, such as `MATCH(1,(A1:A5>2)*(C1:C5="fig"),0)`, stay uncalculated.

Use `SetDynamicArrayFormula` to specify a dynamic result explicitly, including for expressions whose outer function can return either a scalar or an array.

```csharp
using var document = ExcelDocument.Create("dynamic-report.xlsx");
var sheet = document.AddSheet("Results");
sheet.Cell(1, 1).Value(3);
sheet.SetDynamicArrayFormula("G2", "SEQUENCE(A1,2)");
document.Calculate(); // G2:H4 contains 1 through 6
document.Save();
```

`SEQUENCE` produces rectangular numeric results. `FILTER` accepts a row or
column mask of numbers or Booleans, including comparisons, and a scalar
empty-result fallback. Blank mask cells are false; text-mask coercion remains
deferred. Comparisons order numbers before text and text before Booleans, and
values of different types are never equal: `5="5"` is `FALSE`.
`SORT` supports numeric, text, Boolean, and blank sort keys, including
mixed keys, both directions, and sorting rows or columns. Numbers precede text and
Booleans in ascending order; descending order reverses those nonblank groups.
Blanks remain last in either direction and their output cells contain zero, as
in Excel's cached results. Text compares without ASCII case and equal keys keep
their input order. Sort inputs dependent on an unevaluated formula cache remain
deferred. Text sorts a space and punctuation first, then digits, then letters.
Hyphens and apostrophes count only between texts that are otherwise equal. The order
uses the language of `CultureInfo.CurrentCulture`. It was checked against Excel with the
Polish regional format only, where Polish letters have their own places and other accented
Latin letters sort beside their base letter. In other languages the order of signs, digits
and the letters A to Z is the same but not checked against Excel, and lists with letters
outside A to Z keep the stored value. So do lists with letters that a language sorts
together, such as `ch` in Czech, and with other scripts. `UNIQUE` preserves the first
occurrence of distinct rows or columns and supports `exactly_once`. `SORTBY`
sorts by one or more single-row or single-column keys with `SORT`'s collation.
`TRANSPOSE` swaps rows and columns, and `MMULT` multiplies numeric arrays,
returning `#VALUE!` for text, Boolean or blank elements and mismatched shapes.
`VSTACK` and `HSTACK` append arrays and pad shorter inputs with `#N/A`.
`TEXTSPLIT` splits text by column and row delimiters, including arrays of
delimiters, with the ignore-empty, case-insensitive and padding options. These
functions can be nested within this array subset. An array result can fill
100,000 cells, with at most 32 array-expression levels.
`GROUPBY` and `PIVOTBY` group rows (and columns) by one or more key columns
and spill Excel's layout: header rows, function-name rows or columns, subtotals,
grand totals and the "Total"/"Grand Total" labels. They accept LAMBDA functions
of one or two parameters, the eta-reduced `SUM`, `AVERAGE`, `COUNT`, `COUNTA`,
`MAX`, `MIN`, `PRODUCT`, `MEDIAN`, `STDEV.S`, `STDEV.P`, `VAR.S`, `VAR.P`,
`ARRAYTOTEXT`, `CONCAT` and `PERCENTOF`, and `HSTACK` or `VSTACK` vectors of
them, plus every field-header, total-depth, sort-order, filter, field-relationship
and `relative_to` option. Bare function names are saved as Excel's `_xleta.`
lambdas:

```csharp
sheet.SetDynamicArrayFormula("D1", "GROUPBY(A1:A20,B1:B20,HSTACK(SUM,PERCENTOF),3,,-2)");
document.Calculate(); // header rows, one row per region sorted by total, then Total
```

Keys group without ASCII case and sort like `SORT`; keys with punctuation or
non-ASCII letters, value sorting with a `VSTACK` function vector, and `PIVOTBY`
with several value columns, one function and column totals keep their cached
results. The `FORECAST.ETS` functions are calculated when the seasonality argument
gives the season, or 0 for none. Without it the season has to be found, which Excel
does by a rule it does not document. A season that clearly repeats, or a series that
clearly has none, is calculated and other formulas keep their cached results. The same
applies to a season between 60% and 70% of the length of the series, some series of 7 to 13 points, dates
without one common step, and ranges calculated inside the function.
`SetArrayFormula` writes the Excel compatibility prefixes for `SEQUENCE`,
`FILTER`, `SORT` and `UNIQUE`, including nested calls, while preserving literals
and reference text.

Fixed arrays fill the range they were entered in like Excel: one row or column
repeats, cells past the result are `#N/A` and the rest of a larger result is left
out. They update only when the range contains neither another formula nor a merged
range of several cells. Dynamic arrays write
Excel's native dynamic-array metadata, resize their cached range as inputs
change, and clear vacated children. A nonempty cell, fixed array, table, or
merged range that blocks a spill yields `#SPILL!` at the anchor without
overwriting the blocker. Clearing the blocker allows the next calculation to
spill. Value, formula, bulk-value, and clear operations reject edits inside an
active spill; call `ClearArrayFormula` to remove the array first. Array children
participate in same-sheet dependency calculation before caches are written;
a reference to the anchor is scalar. Unsupported expressions remain deferred
with existing caches preserved. Empty results use Excel's rich-value `#CALC!`
metadata. Zero-sized `SEQUENCE` dimensions produce `#CALC!`; negative
dimensions produce `#VALUE!`. The checked-in Excel-produced array corpus
verifies cached results through save and reopen.

Loaded dynamic arrays can resize when their saved child caches still match the
worksheet's original content. If old cells were edited outside the sheet API,
the saved source changed before calculation, the raw Open XML package was
accessed before the sheet, or the source exceeds the bounded ownership scan,
calculation reports `#SPILL!` and keeps ambiguous cells. Clear and re-author the
array only when you own the old range.

Cached reads resolve native rich-value `#CALC!` and `#SPILL!` errors across the
object model, range reads, and forward-only data readers. Unknown or unresolved
rich values retain their ordinary cell fallback. Rich error metadata is limited
to 16 MiB per part and 100,000 entries per collection; readers also honor a
smaller configured metadata limit. Repeated calculation reuses error records,
and images and other rich values keep their existing metadata and relationships.

`sheet.Cell(...).GetValue().Value` preserves the native cached result type, including
Boolean values and text that looks numeric, such as the result of `="12"`.

Calculation honors the workbook's 1900 or 1904 date system. In the 1900 system,
`DATE` and date-part functions retain Excel's fictitious February 29, 1900.
When converting serial 60 to `DateTime`, `ExcelDateSystemConverter.FromSerial`
uses February 28 because .NET cannot represent that fictitious date. The
checked-in Excel-produced corpus verifies function composition, named and
cross-sheet references, typed errors, rounding, and both date systems through
calculation, save, and reopen.

Whole columns and rows such as `SUM(A:A)`, `COUNTIF(C:C,"")` and
`VLOOKUP(5,A:C,3,FALSE)` calculate at their full size: blank criteria count the empty
rows, and `ROWS` and `COLUMNS` return the sheet's dimensions. Only the used rows are read, up to
4,194,304 cells for the ranges of one formula. A formula over that limit keeps its cached value.

A dependency chain can have any length. Set `Calculation.MaxDependencyDepth` to limit the
formula cells per chain when you calculate workbooks you don't trust. The
expression-nesting limit applies separately within each cell. A formula past the
dependency limit, or in or behind a circular reference, keeps its cached value and is
marked dirty; unrelated formulas still calculate.
The independent corpus includes forward and reverse
300-cell chains and a circular-reference workbook, with cache recovery and
diagnostics verified after save and reopen. Circular caches from Excel are
preserved as input evidence rather than treated as a numeric cycle solution.

For bounded row-memory XLSX exports, set `RequireStreaming = true` in
`ExcelWriterOptions`. With `WriteDataReader`, also set
`SharedStrings = false` and `AutoFit = false`; tables require headers.
With `WriteRows`, turn off tables and automatic sizing. Incompatible options
are rejected before source rows are consumed or destination bytes are written.

```csharp
using var document = ExcelDocument.Load("report.xlsx");

var formulas = document.InspectFormulas();
Console.WriteLine(formulas.ToMarkdown());
Console.WriteLine($"Maximum dependency depth: {formulas.DependencyGraph.MaxDependencyDepth}");

foreach (var cycle in formulas.DependencyGraph.CircularReferences) {
    Console.WriteLine("Circular: " + string.Join(" -> ", cycle.References));
}

foreach (var formula in formulas.Formulas.Where(f => !f.IsSupportedByOfficeIMO)) {
    Console.WriteLine($"{formula.SheetName}!{formula.CellReference}: {formula.UnsupportedReason}");
}

int calculated = document.Calculate();
document.Save("report.xlsx", new ExcelSaveOptions {
    EvaluateFormulasBeforeSave = true,
    ForceFullCalculationOnOpen = true
});
```

### TEXTJOIN formula storage

Author `TEXTJOIN` through the normal cell and array-formula APIs. The writer stores these calls as `_xlfn.TEXTJOIN` in XLSX, including nested calls; `GetFormulaText` exposes the stored spelling. Existing prefixes, string literals, quoted worksheet names and structured references retain their text. Prefix expansion is checked against the 8,192-character formula limit.

`Calculate()` supports both empty-cell policies, quoted worksheet names with punctuation, and typed error propagation through `TEXTJOIN`, `CONCAT` and `CONCATENATE`. Ordinary text such as `#N/A` remains text. Joined results above the 32,767-character cell-text limit become `#VALUE!`. The evaluator remains bounded by its supported expression and range contracts. Rejected prefix expansion preserves existing cells and in-cell images.

### IFNA, MINIFS and MAXIFS formula storage

Author these functions through `CellFormula` or `SetArrayFormula` using ordinary names. The shared writer stores their [XLSX future-function prefixes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf), including nested calls: `IFNA(NA(),99)` becomes `_xlfn.IFNA(NA(),99)`. `GetFormulaText` returns the stored spelling. String literals, quoted sheet names and existing prefixes retain their text; oversized prefix expansion rejects the write before changing cells.

The [native Excel reference](../Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/excel-future-functions-v16.113.3.json) covers 32 normal and single-cell array formulas, typed errors, no-match extrema and a native operand edit. Buffered and materialized authoring, saved/reopened calculation and escaped literal/reference text have separate regression coverage. The writer stores the prefixes of the other newer functions it knows in the same way, among them `XLOOKUP`, `LET`, `LAMBDA`, `TEXTSPLIT` and the `.DIST` and `.INV` statistics functions.

### Referenced values in aggregates

`AVERAGEIF` and `AVERAGEIFS` return typed `#DIV/0!` when fully qualified inputs yield no numeric matches. `IFERROR` can handle that error; `IFNA` propagates it. Unsupported expressions, unresolved inputs and range-budget failures remain unevaluated and retain their existing caches. Selected typed errors propagate through conditional sums, averages and extrema. Typed error criteria match the same error type and remain distinct from ordinary text such as `"#N/A"`. The nonblank criterion `"<>"` is supported. No-match `MINIFS`/`MAXIFS` return zero; extrema over matched nonnumeric values remain unevaluated. The [fresh native Excel reference](../Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/numbers-conditional-aggregates-v14.5-decode.json) covers empty averages, 98 typed-error and criterion cases, dependent error handlers, save/reopen and operand edits.

`Calculate()` preserves referenced types for numeric aggregates. `MINA`, `MAXA` and `AVERAGEA` include Boolean values as one or zero and referenced text as zero, skip blank cells, and preserve typed errors. Empty `MINA` and `MAXA` ranges return zero; empty `AVERAGEA` ranges return `#DIV/0!`. Ordinary numeric aggregates skip referenced Boolean and text values, including numeric-looking strings. Boolean formula results and selected text results retain their types through references and saved caches. `SUMSQ`, `LARGE` and `SMALL` filter referenced data values; the rank argument keeps scalar coercion. Scalar numeric coercion remains available. Positional statistical helpers require numeric-only ranges; mixed-type series remain unevaluated rather than losing their paired coordinates.

### Preflight a workbook before choosing a workflow

```csharp
using var document = ExcelDocument.Load(
    "incoming.xlsx",
    new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });

ExcelFeatureReport report = document.InspectFeatures();

try {
    report.EnsureCan(ExcelPreflightCapability.EditWorkbookStructure);
} catch (InvalidOperationException ex) {
    Console.WriteLine(ex.Message);
}

if (!report.Can(ExcelPreflightCapability.ExportPdfReport)) {
    Console.WriteLine(report.ToMarkdown());
}
```

Use workflow preflight when an application needs to decide whether a workbook is safe for readback, cell-value edits, structure-changing edits, cached-formula reads, OfficeIMO formula calculation, template binding, or first-party PDF report export. Preserve-only features such as macros, unsupported imported interaction markup, threaded comments, external links, custom XML, OLE objects, and form controls are reported with package details instead of being silently ignored.

### Raw package parts

`ExcelDocument.Parts` reads and edits the parts OfficeIMO does not model. `List()` returns every part with its
content type, `GetRelatedParts(sourceUri)` the parts a part (or, with `null`, the package) relates to, and
`ReadXml`/`ReadBytes` a part's content; reading a worksheet or styles part includes edits not saved yet. `Add`
creates a part with its content type and relationship, `Replace` swaps its content and `Remove` deletes it with its
relationships. Parts the workbook model owns (workbook, worksheets, styles, shared strings, tables, charts, comments
and the like) are read-only here.

```csharp
ExcelPackagePartInfo settings = document.Parts.Add(document.Parts.WorkbookUri,
    "https://schemas.example.com/relationships/settings", "application/vnd.example.settings+xml",
    "<settings xmlns=\"urn:example\"><mode>draft</mode></settings>");
document.Parts.Replace(settings.Uri, "<settings xmlns=\"urn:example\"><mode>final</mode></settings>");
string xml = document.Parts.ReadXml(settings.Uri);
```

### External workbook links

A formula or defined name that names another workbook, such as `[Prices.xlsx]Sheet1!B2`,
`SUM('[Prices.xlsx]Q1 Data'!B2:B5)` or `'C:\Data\[Prices.xlsx]Sheet1'!B2`, creates the link Excel stores for it: one
link per workbook file and folder, numbered in order, with the sheets and cells the formulas read. The file keeps
Excel's `[1]Sheet1!B2` form, and `GetFormulaText` and `GetAllNamedRanges` show the workbook name and folder again.
When a save finds a link that no formula, defined name, conditional format, data validation, table or chart uses any
more, it removes the link and renumbers the later ones, as Excel does.

`ExternalLinks` lists the links: the target file, the linked sheet names and the values Excel cached.
`UpdateCachedValues(source)` refreshes the cache from a workbook you load, and `Break()` replaces the formulas that use
the link with their results and removes the link, its defined names and its part; later links are renumbered.

`Calculate()` uses the cached values of a link. Once the link has read a sheet, cells it doesn't list count as empty. A
formula keeps its saved result when the link lists a cell it reads without a value, and when Excel needs the other workbook
open for it, as for `COUNTIF`, `SUMIFS`, `SUBTOTAL`, `RANK` and `OFFSET`. `INDIRECT` to another workbook gives `#REF!`.

```csharp
report["Summary"].Cell(1, 1).Formula("=SUM([Prices.xlsx]Sheet1!B2:B5)");
using var prices = ExcelDocument.Load("Prices.xlsx");
foreach (ExcelExternalLink link in report.ExternalLinks) {
    Console.WriteLine($"[{link.Index}] {link.Target}: {link.CachedValues.Count} cached cells");
}
report.ExternalLinks[0].UpdateCachedValues(prices);
report.ExternalLinks[0].Break();
```

### Strict Open XML

Workbooks Excel saved as "Strict Open XML Spreadsheet" load like any other XLSX, and saving them keeps the Strict
form, including sheets and parts added after loading. Set `StrictOpenXml` to write any workbook in the Strict form:

```csharp
document.Save("report-strict.xlsx", new ExcelSaveOptions { StrictOpenXml = true });
```

### Package and VBA signatures

`InspectSignatures()` and `OfficeDocument.Inspect(path, options).PackageSignatures` remain provider-free. Pass an optional security provider only when creating a package signature or validating its cryptography, package digests, certificate chain, and revocation. OPC timestamp elements are reported as structural evidence; this shared result surface does not claim timestamp-token validation:

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Security;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
ExcelDocument.SignPackage("report.xlsx", security, signingCertificate);
OfficePackageSignatureValidationReport validation =
    ExcelDocument.ValidateSignatures("report.xlsx", security);
```

`OfficeDocument.Inspect(path, options).VbaSignatures`, `ValidateVbaSignatures(...)`, and `SignVbaProject(...)` use the managed bounded VBA core shared with Word and PowerPoint. It creates and validates legacy, agile, and V3 carriers in `.xlsm`, `.xltm`, `.xlam`, and `.xlsb` on every supported platform through an explicit `IOfficeSecurityProvider`. A registered Microsoft Office SIP is an optional Windows differential check, not a signing dependency. Sign the VBA project before applying an OPC package signature.

### DataTable and JSON exchange

JSON, JSON Lines, YAML and XML conversions live in [`OfficeIMO.Data.Conversions.Excel`](../Sources/OfficeIMO.Data.Conversions.Excel/README.md).

```csharp
using System.Data;
using System.Text.Json.Nodes;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel;

using var document = ExcelDocument.Load("data.xlsx");
var sheet = document["Data"];

DataTable table = sheet.ToDataTable("A1:C100");
JsonNode? json = sheet.ToJson(new DataConversionOptions { Range = "A1:C100" });

using var rows = StructuredDataReader.Open(new MemoryStream("[{\"Name\":\"Gamma\",\"Amount\":30}]"u8.ToArray()), DataFormat.Json);
sheet.InsertDataReader(rows, startRow: 8, startColumn: 1, createTable: false);
```

### Template markers

```csharp
using var document = ExcelDocument.Load("invoice-template.xlsx");

int replacements = document.ApplyTemplate(new Dictionary<string, object?> {
    ["Invoice.Number"] = "INV-001",
    ["Customer.Name"] = "Adatum",
    ["Total"] = 123.45m
});

var template = document.InspectTemplate(new {
    Invoice = new { Number = "INV-001" },
    Customer = new { Name = "Adatum" },
    Total = 123.45m
});

template.EnsureAllMarkersBound();
document.Save("invoice.xlsx");
```

A marker that fills a whole cell writes its value: numbers, dates, times and
booleans stay what they are and take the number format of the template cell.
A marker inside other text writes text. So does a whole-cell marker when a
cell cannot show the value the same way: a format without a match in Excel, such
as `{{Date:MMMM yyyy}}` or `{{Amount:0.##}}`, a date in a calendar that is not
Gregorian, a number with more than 15 digits, or a `DateTimeOffset` while
`DateTimeOffsetWriteMode` is `Text`. Totals skip text, so give amounts a format
such as `{{Amount:0.00}}`.

`ApplyTemplateRows` repeats a row for each item. With `{{Name}}` and
`{{Amount}}` in row 2 and the formula `SUM(B2)` in B3, the total covers every
copied row:

```csharp
using var document = ExcelDocument.Load("invoice-template.xlsx");

document["Invoice"].ApplyTemplateRows(2, new[] {
    new { Name = "Desk", Amount = 420m },
    new { Name = "Lamp", Amount = 60m },
    new { Name = "Chair", Amount = 180m }
});

document.Save("invoice.xlsx"); // the total moved to B5 and reads SUM(B2:B4)
```

Set `RowsPerItem` to repeat several rows together. Here row 2 holds
`Order {{Number}}`, row 3 holds `{{Lines.Product}}` and `{{Lines.Amount}}`, and
row 4 holds `SUBTOTAL(9,B3)`. Row 3 repeats for each entry of `Lines`, and each
total covers the lines of its own order. `SUBTOTAL(9,B2:B4)` below the block
adds all orders without counting their totals twice.

```csharp
document["Orders"].ApplyTemplateRows(2, new[] {
    new { Number = "SO-1001", Lines = new[] {
        new { Product = "Desk", Amount = 420m },
        new { Product = "Lamp", Amount = 60m } } },
    new { Number = "SO-1002", Lines = new[] {
        new { Product = "Chair", Amount = 180m } } }
}, new ExcelTemplateOptions { RowsPerItem = 3 });
```

- Ranges that end on the repeated rows cover all copies, in formulas of any
  sheet, defined names, charts, conditional formats, validations and print
  areas. So does a single cell where the function reads a range, as in `SUM(B2)`.
- When a reference covers only some rows of a block, functions such as `SUM`
  and defined names get a list of the repeated cells. `SUMIF`, `COUNTIF`,
  `VLOOKUP` and similar functions, print areas and filters cover everything
  from the first to the last copy, headings and totals included. A formula that
  would need more than Excel's 255 arguments or 8,192 characters, or 255 characters
  in a data validation, is rejected before the sheet changes.
- Whatever takes a single range, such as `SUMPRODUCT`, `AGGREGATE` with
  function 14 to 19, chart data, sparklines and pivot sources, has to cover all
  rows of a block. With only some of them, `ApplyTemplateRows` throws before it
  changes the sheet.
- These keep the first copy: other references to one cell, such as `B2*2` or
  `=B2`, names for one cell, series names, chart titles, and chart data that
  runs along a row.
- Formulas in the repeated rows use the cells of their own copy. A conditional
  format or validation is split where items with different numbers of lines need
  different formulas; otherwise one rule covers all copies.
- Without items, one copy of the rows stays with its marker cells empty, so
  totals give 0. A list without entries does the same inside its block.
  An item that has no such property at all follows `MissingValueBehavior`.
- `{{Lines.Count}}` gives the number of entries. One row can repeat for one
  list, and lists inside list entries do not repeat.
- Row heights, styles, merged cells, conditional formats and validations are
  repeated. Pictures, shapes, sparklines, comments and hyperlinks stay with the
  first copy; use an `ExcelTemplateImage` value for a picture in every row.

### Comments and conditional formatting

```csharp
using var document = ExcelDocument.Load("review.xlsx");
var sheet = document["Data"];

sheet.AddComment("A1", "Review total", author: "Alice", initials: "AA");
sheet.UpdateComments(new ExcelCommentFilter { TextContains = "total" }, "Total reviewed", author: "Carol", initials: "CC");

sheet.Range("C2:C100").ConditionalFormat().ColorScale(OfficeColor.Parse("#FFF0F0"), OfficeColor.Parse("#70AD47"));
sheet.Range("D2:D100").ConditionalFormat().DataBar(OfficeColor.Parse("#5B9BD5"));

// The same lifecycle covers imported classic and Office extension rules.
var rules = sheet.GetConditionalFormattingRules("C2:D100");
var copied = sheet.CloneConditionalFormattingRule(rules[0], "E2:E100");
copied.Priority = 1;
sheet.UpdateConditionalFormattingRule(copied);

document.Save();
```

For extension-only visuals, use the same format-neutral model rather than a
second Open XML-specific API:

```csharp
sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
    Source = ExcelConditionalFormattingSource.Office2010Extension,
    Range = "F2:F100",
    Type = ExcelConditionalFormatType.DataBar,
    DataBarColor = OfficeColor.Parse("#4472C4"),
    DataBarBorderColor = OfficeColor.Parse("#203864"),
    DataBarNegativeColor = OfficeColor.Parse("#C00000"),
    DataBarAxisColor = OfficeColor.Parse("#000000"),
    DataBarBorder = true,
    DataBarGradient = false,
    DataBarThresholds = new[] {
        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMinimum },
        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMaximum }
    }
});
```

`GetConditionalFormattingRules`, `AddConditionalFormattingRule`,
`UpdateConditionalFormattingRule`, `CloneConditionalFormattingRule`,
`ReorderConditionalFormattingRules`, `RemoveConditionalFormattingRule`, and
`ClearConditionalFormatting` manage standard and Office extension rules through
one API. Common edits do not reserialize unchanged formulas or visuals, so
unrecognized imported attributes and extension children are retained. Excel
image/PDF projection emits stable diagnostics when extension semantics are
approximated or omitted; native XLS export rejects extension-only rules rather
than silently discarding them.

### Set several column widths

Use `SetColumnWidths` to apply positive widths in one worksheet update:

```csharp
sheet.ColumnWidths(new Dictionary<int, ExcelColumnWidth> {
    [1] = ExcelColumnWidth.Characters(24),
    [2] = ExcelColumnWidth.Length(OfficeLength.Centimeters(3)),
    [3] = ExcelColumnWidth.Characters(18)
});
sheet.RowHeight(1, OfficeLength.Points(24));

ExcelColumnWidth? columnWidth = sheet.GetColumnDefinitions()[0].Width;
OfficeLength? rowHeight = sheet.GetRowDefinitions()[0].Height;
Console.WriteLine(columnWidth?.CharacterCount);
Console.WriteLine(rowHeight?.ToPoints());
```

Indexes are 1-based. The method preserves column styles, visibility and outline
metadata. It validates the complete map before changing widths and clamps widths
above Excel's 255-character limit. Use `SetColumnWidth` to clear an individual
custom width with `default` or a non-positive dimension. Physical widths resolve
through the workbook default font and round to the nearest 96-DPI pixel. Row
heights accept the same type: lengths retain their physical height, while
characters use the default font digit advance without column padding.
Manually assigned widths do not mark a column as already auto-fitted. A later
`AutoFitColumns` or `AutoFitColumnsFor` can resize them, including after reopening
the workbook.

Wrap a block with `sheet.Range("A1:A20").WrapText()`. For sparse cells, style
them inside `Batch`, which saves the stylesheet once while preserving each cell's
other formatting:

```csharp
sheet.Batch(batch => {
    batch.Cell(1, 1).WrapText = true;
    batch.Cell(3, 2).WrapText = true;
});
```
Pass `wrapText: false` to clear wrapping for the selected cells.

### Tune larger exports

```csharp
using var document = ExcelDocument.Create("large-report.xlsx");
document.Execution.Mode = ExcelExecutionMode.Auto;
document.Execution.MaxDegreeOfParallelism = Environment.ProcessorCount;
document.Execution.SaveWorksheetAfterAutoFit = false;
```

For a new workbook that only contains tabular data, use the bounded writer. It
writes each source row once and keeps workbook metadata instead of source rows:

```csharp
using (var writer = ExcelDocument.CreateWriter("large-export.xlsx", new ExcelWriterOptions { CreateTable = true, IncludeCellReferences = false })) {
    writer.WriteTable("Events", rows);
}
```

`WriteTable` accepts `IEnumerable<T>`, `DataTable`, or an open `IDataReader`;
`WriteTableAsync` accepts `IAsyncEnumerable<T>`. The caller retains ownership of a supplied reader. Use an
explicit schema and callback to select columns or avoid property reflection:

```csharp
using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = true, LeaveOpen = true })) {
    await writer.WriteTableAsync("Events", GetRowsAsync(cancellationToken),
        new[] { "Id", "Name", "Created", "Active" },
        static (row, item) => row.Write(item.Id).Write(item.Name)
            .Write(item.Created).Write(item.Active), cancellationToken);
}
// Dispose finalizes the ZIP package before its bytes are read.
output.Position = 0;
```

Both synchronous and asynchronous sources support tables. Inline text is the
default. Shared-string planning and automatic column sizing use the editable
workbook API, such as `sheet.InsertDataReader(...)` or `sheet.InsertDataTable(...)`
followed by `document.Save(...)`; the bounded writer rejects those settings.

Declare styles before writing when rows or columns need default formatting:

```csharp
var options = new ExcelWriterOptions {
    Styles = new Dictionary<string, ExcelStyleDefinition> {
        ["Emphasis"] = new() { Bold = true, BackgroundColor = OfficeColor.Yellow },
        ["Amount"] = new() { NumberFormat = "0.00" }
    },
    DefaultRowStyle = "Emphasis",
    ColumnStyles = new Dictionary<int, string> { [2] = "Amount" },
    LeaveOpen = true
};
using (var writer = ExcelDocument.CreateWriter(output, options)) {
    writer.WriteTable("Data", rows, ["Name", "Amount", "Created", "Comment"],
        static (row, item) => row.Write(item.Name).Write(item.Amount)
            .Write(item.Created).Write(item.Comment));
}
```

Styles form a fixed catalog, including automatic temporal variants, limited to
64,000 cell formats. `DefaultRowStyle` applies to data rows. `ColumnStyles` uses
1-based schema columns and formats the entire column, including headers.
`SetRowStyle` selects a complete row style before its first cell; null clears
the row default. `SetNextCellStyle` overrides the next cell. These selections
do not merge individual properties. Dates and durations retain visual styles
while receiving automatic number formats unless a definition supplies its own.
`WriteBlank` writes a blank cell; `Write((string?)null)` retains empty-text behavior.
Reader and DataTable database nulls become blank cells.

Named definitions remain available through `GetNamedStyles` after loading the
exported workbook. For an editable workbook, use `document.DefineNamedStyle(...)`
and `sheet.ApplyNamedStyle(...)`.

A file destination is published atomically when the writer is disposed after
successful writes. A failed or canceled stream export may contain a partial
package; discard or reset it before reuse. The destination stream stays open after the writer is
disposed unless `LeaveOpen = false` is set in `ExcelWriterOptions`. Seek explicitly before reading it.

On .NET 8 and later, UTF-8 text can be written without creating a string:

```csharp
byte[][] names = [System.Text.Encoding.UTF8.GetBytes("Zażółć 🚀")];
using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = true, LeaveOpen = true })) {
    writer.WriteTable("Names", names, ["Name"],
        static (row, utf8) => row.WriteUtf8(utf8));
}
```

The callback consumes the bytes during the call, escapes XML markup, preserves
whitespace and carriage returns, and rejects invalid UTF-8 or text longer than
Excel's 32,767-character limit.

### Report builder

```csharp
using var document = ExcelDocument.Create("composed-report.xlsx");

ExcelReportBuilder composer = document.AddSheet("Report").Report();
composer.Title("Demo Report", "Generated with OfficeIMO.Excel");
composer.Callout(OfficeIMO.OfficeCalloutKind.Info, "Heads up", "Generated via the fluent API");
composer.Section("Summary");
composer.PropertiesGrid(new (string, object?)[] {
    ("Author", "OfficeIMO"),
    ("Date", DateTime.Today.ToString("yyyy-MM-dd"))
});

var items = new[] {
    new { Name = "Alice", Score = 90, Status = "OK" },
    new { Name = "Bob", Score = 80, Status = "Warning" }
};

composer.AddTable(items, title: "Scores", visuals: visuals => {
    visuals.NumericColumnDecimals["Score"] = 0;
    visuals.TextBackgrounds["Status"] = new Dictionary<string, OfficeColor> {
        ["Warning"] = OfficeColor.Parse("#FFF3CD")
    };
});

composer.Sheet.PageSetup.Header.Center.Text = "Demo Report";
composer.Sheet.PageSetup.Footer.Right.Text = "Page &P of &N";
composer.Finish(autoFitColumns: true);

document.Save();
```

When rows already have a fixed schema, pass a `DataTable` directly. This keeps
its column order and avoids generic object flattening. Fixed-schema tables allow
up to 5,000,000 cells by default, including the header row. Set `MaxRows`,
`MaxColumns`, or `MaxCells` in the configuration callback when a report needs a
different bounded limit. Excel's worksheet row and column limits still apply;
select or split data that exceeds them.

```csharp
using System.Data;
using OfficeIMO.Excel;

var rows = new DataTable("Members");
rows.Columns.Add("Enabled", typeof(bool));
rows.Columns.Add("AD State", typeof(string));
rows.Rows.Add(true, "Enabled");
rows.Rows.Add(false, "Disabled");

using var document = ExcelDocument.Create("members.xlsx");
ExcelReportBuilder composer = document.AddSheet("Members").Report();
composer.AddTable(
    rows,
    title: "Members",
    configure: options => options.Columns = new[] { "Enabled", "AD State" });
composer.Finish(autoFitColumns: true);
document.Save();
```

## Active worksheet

Set `ActiveSheet` to choose the worksheet that spreadsheet applications show when the workbook opens. `ActiveSheet` and `ActiveSheetIndex` read it back without building an inspection snapshot.

```csharp
document.ActiveSheet = document["Details"];
ExcelSheet? active = document.ActiveSheet;
int index = document.ActiveSheetIndex;
```

Both resolve the first workbook view's `activeTab` in workbook-tab order. A missing value selects the first tab, and a value past the last tab selects the last. `ActiveSheetIndex` is relative to `Sheets`, which contains worksheets only. When the selected tab is a preserved chartsheet or another non-worksheet tab, or the workbook has no worksheets, the getters report `null` and `-1`. Hidden worksheets cannot be set active.

## Worksheet print areas

Set one or several local A1 selections with `sheet.PageSetup.PrintArea`; setting `null` removes it. Sheet names containing commas or apostrophes can be quoted; whole-row and whole-column selections are also supported.

```csharp
sheet.PageSetup.PrintArea = "B2:D20,F2:H20";
IReadOnlyList<string> areas = sheet.PageSetup.PrintAreas;
string? definedNameText = sheet.PageSetup.PrintArea;
```

`PrintAreas` returns the individual stored references and `PrintArea` the complete defined-name text. The setter validates all areas before replacing the previous selection and rejects references to another worksheet or workbook.

Explicit row heights and `AutoFitRow`/`AutoFitRows` results are stored in points. Generated worksheets retain a neutral sheet view so desktop Excel reads those heights consistently. Clearing frozen panes retains other view settings and removes the pane and its selections. Auto-fit no longer inflates stored heights by 1.5; existing stored workbook heights remain unchanged when loaded.

## Managed image export

Ranges, worksheets, and workbook batches can be exported as PNG, JPEG, TIFF, lossless WebP, or SVG:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;

byte[] tiff = sheet.Range("A1:F20").ToImage(new ExcelImageExportOptions {
    Format = OfficeImageExportFormat.Tiff,
    Gridlines = null,
    RasterEncoding = new OfficeRasterEncodingOptions {
        Tiff = new OfficeTiffEncodeOptions { Compression = OfficeTiffCompression.PackBits }
    }
}).Bytes;

document.SaveAsImages("preview-images", new ExcelImageExportOptions {
    PageSelector = OfficeIMO.OfficePageSelector.Parse("Summary,Data"),
    MaxOutputWidth = 1600,
    MaxOutputHeight = 1200,
    Format = OfficeImageExportFormat.Webp
});

sheet.SaveAsImages("print-area-pages", new ExcelImageExportOptions {
    Scope = ExcelImageExportScope.PrintArea,
    PageBreaks = ExcelImageExportPageBreaks.Manual,
    Gridlines = null,
    Format = OfficeImageExportFormat.Png
});
```

Excel layout, print-title, page-setup, and header/footer composition stays in `OfficeIMO.Excel`; final sizing and encoding are delegated once to `OfficeIMO.Drawing`. Worksheet batches can use print-area segments or manual page breaks without routing through a workbook export.

Charts use the same managed image contract and preserve their anchored dimensions:

```csharp
ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "RevenueTable",
    new ExcelChartOptions { Row = 1, Column = 5, Title = "Revenue trend" });

chart.SaveAsImage("revenue-chart.png", new OfficeChartImageExportOptions {
    BackgroundColor = OfficeIMO.OfficeColor.White
});
chart.SaveAsImage("revenue-chart.svg", new OfficeChartImageExportOptions {
    Format = OfficeImageExportFormat.Svg
});
```

`ChartRendering.Fidelity = OfficeChartFidelity.BestEffort` on `ExcelImageExportOptions` or `ExcelPdfExportOptions` also draws chart formatting that strict export rejects, such as differing pie label layouts or slice explosions it cannot reproduce, and reports each approximation as a `chart-approximation` warning.

`ToImage(options)` returns the encoded image as an `OfficeImageExportResult`. `OnReport` on the options receives the fidelity diagnostics; `ToImageAsync(options)` uses it too. Single-image and batch saves return `OfficeConversionReport`, preserve caller-owned streams and support cancellation. `LossPolicy = OfficeLossPolicy.Fail` rejects diagnosed loss before writing, and `FileConflict` controls existing files. One `ExcelImageExportOptions` type holds range, sheet, print-area, content, font and encoding settings. Columns and rows without a stored size get the size Excel gives them, from the default font of the workbook and the default row height of the worksheet, and rows with larger, wrapped or rotated text grow to fit it. PDF files use the same heights. `DefaultRowHeight` sets one fixed height for such rows instead. `DefaultColumnWidth` sets another width, unless the worksheet stores a default or base column width, which comes first. Both are `OfficeLength` values.

## Content provenance

Add the `OfficeIMO` front-door package for the shared inspection entry point.

`OfficeIMO.OfficeDocument.Inspect("input.xlsx", new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!` reports C2PA and AI-specific IPTC metadata in the workbook and its supported embedded images. `ExcelDocument.RemoveProvenance("input.xlsx", "clean.xlsx")` removes the selected carriers. Signed-package mutation is blocked unless `OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures` is selected explicitly. Optional cryptographic C2PA verification remains in `OfficeIMO.Security`.

When the workbook is already in memory, inspect its encoded package bytes directly. This overload validates the package and inspects supported provenance without accessing the filesystem:

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Provenance;

static OfficeProvenanceReport InspectUploadedExcel(byte[] packageBytes) =>
    OfficeIMO.OfficeDocument.Inspect(new MemoryStream(packageBytes), "upload.xlsx",
        new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!;
```

## Concealed-content inspection and cleanup

`OfficeDocument.Inspect(path, new OfficeInspectOptions { ContentSafety = new OfficeContentSafetyOptions() }).ContentSafety` reports hidden sheets/rows/columns, zero geometry, tiny or transparent text, `;;;` hidden display formats, resolved low contrast, comments, hidden defined names, drawing runs/fields and ancestor groups, drawing alternative text, and Unicode evidence across XLSX/XLSM/XLSB and supported legacy XLS input. `ExcelDocument.RemoveSelectedContent(...)` clears only reviewed current payloads, isolates shared-string edits per referencing cell, and writes the original physical format. Conditional-format rendering is diagnosed rather than guessed; signed legacy XLS cleanup fails closed.

## VBA source editing

`GetVbaProject()` and `SetVbaProject(OfficeVbaProject, ...)` use the
[shared native VBA model](officeimo.core-guide.md#native-vba-projects).
They read/edit source without executing it or requiring Office, Python, or a new
runtime dependency:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

var project = OfficeVbaProject.Create("Automation");
project.AddModule("Helpers",
    "Public Function Value() As Long\r\nValue = 42\r\nEnd Function\r\n");
using var document = ExcelDocument.Create("automation.xlsm");
document.AddSheet("Data");
document.VbaProject(project);
document.Save();
```

For an existing workbook, load it, call `GetVbaProject()`, edit the detached
project, and apply it with `SetVbaProject`. Workbook document modules retain their
base-class identity and must match an existing workbook code name. Worksheet and
chart-sheet modules must match exactly one existing sheet code name and host type;
the display name is not used to infer a binding. Foreign document classes are rejected.
Save in a macro-enabled Open XML format. Source and reference edits preserve unrelated
workbook parts and follow the shared model's preservation policy.

Changing a signed VBA project fails by default. Pass
`new OfficeVbaEditOptions { RemoveSignatures = true }` to remove invalidated
VBA signatures explicitly, then re-sign the edited project. An unchanged project
keeps its original bytes and signatures. This source API does not edit the VBA
carrier in binary `.xls` or `.xlsb` files.
