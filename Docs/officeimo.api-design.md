# OfficeIMO and PSWriteOffice API design

This document is the design contract for the OfficeIMO and PSWriteOffice public API: the rules every C# type and PowerShell command follows, and the shared vocabulary between them. Package READMEs and support matrices describe what each package does; open work belongs in the [roadmap](ROADMAP.md#unified-public-api). A new type, member or command follows these rules; a change that cannot follow them changes this document first.

## Principles

1. **One vocabulary, two languages.** A concept has one name in C# and PowerShell: `Heading`, `Paragraph`, `Text`, `List`, `Table`, `Chart`, `Image`, `Theme`, `Sheet`, `Slide`, `Page`. A C# developer reading a PowerShell script, or the reverse, recognizes every word.
2. **Designed by default.** Every new document starts from a theme. A plain `Export-OfficeExcel`, `WordTable` or `PowerPointSlide -Title` result is presentable without extra parameters. Styling is for brand and intent, not for repairing defaults.
3. **One way to do each thing.** Each capability has one public entry point. There are no twin aliases, "simple" and "structured" variants or parallel builder APIs.
4. **Small and large jobs share one API.** The one-liner and the 100,000-file batch use the same commands. Scale comes from streaming, parallelism and resumable batches, not from a separate expert API.
5. **No silent surprises.** Failures throw or write errors. Conversions report what they could not carry. File-changing commands support `-WhatIf`. Nothing silently becomes a folder or overwrites a file the user asked to keep.
6. **Public means supported.** A public C# type or PowerShell command exists because users need it and it is documented. Implementation detail is internal. PSWriteOffice uses only the public C# API; if it needs something the library lacks, that becomes a library feature.
7. **Pay only for what you use.** Installing a format package brings that format, not other format engines. Conversions between formats live in adapter packages; the `OfficeIMO` package bundles the common set for people who want everything.

## Scope

| Tier | Areas | Treatment |
| --- | --- | --- |
| 1 | Word, Excel, PowerPoint, PDF, Markdown, Core (theme, units, results), Reader and search, conversion | Full contract in C# and PowerShell, visual review of output |
| 2 | Visio, HTML, RTF, OpenDocument, CSV, email, Project, Access, EPUB, OneNote, iWork, Jupyter, YAML, TOML, AsciiDoc, LaTeX, Confluence, OCR | Shared lifecycle, naming, parameters, units, results and conversion routes |
| Outside PSWriteOffice | Electronic invoices | The C# `OfficeIMO.Invoicing*` packages only |

## Shared foundations (OfficeIMO.Core)

These types are the common language between every format and both languages.

### Namespaces

Format types live in the format's namespace (`OfficeIMO.Word`, `OfficeIMO.Excel`). Everything shared lives in `OfficeIMO`: `OfficeLength`, `OfficeColor`, `OfficeColorRole`, `OfficeTheme`, page sizes, the image export types (`OfficeImageFormat`, `OfficeImageExportFormat`, `OfficeImageExportOptions`, `OfficeImageExportResult`, `OfficeImageFit`, `OfficeImageSourceCrop`, `OfficeImageInfo`), the whole chart contract (`OfficeChartData`, `OfficeSeries`, `OfficeChartSnapshot`, `OfficeChartStyle`, `OfficeChartLayout`, `OfficeChartOptions` and the chart value enums), the text formatting types (`OfficeAlignment`, `OfficeTextDecorationStyle`, `OfficeTextBaseline`, `OfficeCapitalization`, `OfficeBorderSide`), `OfficeHeaderFooterKind`, `OfficeLineSpacing`, `OfficeRect`, `OfficeInsets`, diagnostics and reports, `OfficeConverter` and the batch types. `OfficeDocumentFormat` names formats.

`OfficeIMO.Drawing` holds the drawing scene and renderers (`OfficeDrawing`, `OfficeChartDrawingRenderer`), raster codecs and the drawing primitives (`OfficeShapeFill`, `OfficeStrokeDashStyle`, `OfficePresetShapeType`, `OfficeLineMarkerKind`, `OfficeConnectorKind`, `OfficeDiagramKind`). A caller who adds tables, charts and images to a document needs only `using OfficeIMO;` and the format namespace. Renderer primitives such as `OfficeShape` and `OfficePoint` work in unit-free local path space.

### Lengths

`OfficeLength` is a value type for public geometry: page margins, spacing, image sizes, shape positions and slide coordinates.

```csharp
OfficeLength.Points(12)
OfficeLength.Centimeters(2.5)
OfficeLength.Inches(1)
OfficeLength.Millimeters(10)
OfficeLength.Pixels(96)            // at 96 DPI
OfficeLength.Parse("2.5cm")        // invariant culture
```

- It stores whole EMUs (`long`), which represent points, inches, centimeters, millimeters and 96-DPI pixels exactly. Formats with coarser units (twips, half-points) round to nearest at write time.
- It implements `IEquatable`, `IComparable`, `IFormattable` and `TryParse`. Parsing is culture-invariant (`2.5cm`, never `2,5cm`).
- C# has no implicit conversion from numbers; the unit is always visible in code.
- Public methods never take raw EMUs, twips or half-points, and parameter names never carry a unit suffix (`Width`, not `WidthCm` or `HeightPixels`).
- Rectangles and insets are `OfficeRect` (`Left`, `Top`, `Width`, `Height`, with computed `Right` and `Bottom`) and `OfficeInsets` (`Left`, `Top`, `Right`, `Bottom`, `Uniform(length)`), both in `OfficeLength`.
- Word, PowerPoint, PDF, OpenDocument and shared rich text paragraphs use `OfficeLineSpacing`. `Multiple(double)` scales the line advance. `Exact(OfficeLength)` and `AtLeast(OfficeLength)` specify a physical height. PDF styles use `NaturalLineHeightMultiplier` for the natural height in minimum spacing mode. RTF keeps `RtfLineSpacing` for the renderer's automatic spacing.
- Relative table widths need a format value that distinguishes a physical length, a percentage, Auto and Nil (`RtfTableWidth` in RTF); a standalone `OfficeLength` cannot represent them.
- RTF lengths are `OfficeLength`; readers and writers convert to twips, half-points and the whole points of page-border spacing, so whole native values round-trip exactly. Picture source sizes (pixels or metafile units), scale and shading percentages, and raw control parameters on shapes and fields stay numeric because they are not lengths.
- iWork lengths are `OfficeLength` too. iWork stores single-precision points, and the model keeps the stored values, so a document read and saved again is unchanged. A float point value converted to EMUs and back is exact below about 1,000 points and may differ by one EMU above that. Line-spacing multipliers, em-based tracking and indents, marker scale and rotation stay numbers.
- OneNote is an authoring model, so its layout, page and picture sizes are `OfficeLength`; the writer converts them to the half-inch units of the file format.
- The Google Docs and Google Slides batch models stay numeric in points. They mirror the requests the Google APIs accept, whose dimensions are a magnitude and a `PT` unit. Authoring goes through the Word and PowerPoint documents that the batches are compiled from.
- Excel column widths and row heights are the exception: Excel measures columns in characters of the default font. They take an `ExcelColumnWidth` (characters, or a length converted through the workbook's default font).
- PDF native read/edit geometry stays numeric in the source page's default user space. One unit is `/UserUnit` physical points (1/72 inch each), defaulting to one point. This preserves source coordinates, matrices, form and annotation appearances and editing tolerances; annotation and form-field rectangles are such numbers. Visual read/edit coordinates and displayed-edge crop distances are numeric physical points, with each API documenting its origin and axis after crop, rotation and `/UserUnit` mapping. Physical authoring, content stamps (text, image, watermark) and output-sheet dimensions use `OfficeLength`.

In PowerShell a length parameter accepts a number, meaning points, or a value with a unit. PowerShell passes unit values unquoted as strings, so `-Width 5cm`, `-SpacingBefore 12pt`, `-Margin 1in` and `-Width 140` all work as written.

### Colors

`OfficeColor` is the only public color type. It accepts `#RRGGBB`, `#RRGGBBAA`, CSS names and theme roles.

- `Accent1`–`Accent6`, `Text`, `TextMuted`, `Background`, `Background2`, `Hyperlink` and `FollowedHyperlink` map to the document's theme slots and keep following the theme when someone changes it in Office.
- `Success`, `Warning` and `Danger` resolve from the theme when written. Office has no slot for them, so they are stored as literal colors.

### Themes

`OfficeTheme` describes a visual identity that every format applies:

- palette: background, text, muted text, six accents and `Success`, `Warning`, `Danger`;
- fonts: heading and body, with fallbacks that render on Windows, macOS and Linux;
- type scale: title, heading levels, body, caption;
- table style: header, banding, borders, padding;
- chart style: series palette, sans-serif axis and title text, light gridlines, label rules;
- spacing rhythm for paragraphs, lists and slide margins.

Built-in themes: `Modern` (the default), `Classic`, `Minimal`, `Boardroom`, `Dark`. `OfficeTheme.FromDocument(path)` reads a corporate theme from an existing `.potx`, `.pptx`, `.dotx`, `.docx`, `.xltx` or `.xlsx`, so a company template drives generated output.

Each format maps the theme to its native constructs: Word styles and theme part; Excel cell styles, table styles and chart formats; PowerPoint master, layouts and theme part; PDF builder defaults; HTML CSS variables.

HTML output has two separate axes. `Style` (`OfficeHtmlStyle`: `Plain`, `WordLike`, `Report`, `GitHubLike`, …) picks the built-in stylesheet and layout; `Theme` (`OfficeTheme?`) supplies the colors and fonts it uses. Every HTML export options type carries both, and the PowerShell HTML option commands take `-Style` and `-Theme`.

A theme applies when a document is created. Loading an existing document never restyles it; `ApplyTheme` does that on request.

### Shared enums and options

- Concepts that exist in several formats have one enum in Core, prefixed `Office`: `OfficeChartType`, `OfficeAlignment`, `OfficeTextVerticalAlignment`, `OfficeImageFormat`, `OfficePageOrientation`, `OfficeHeaderFooterKind` (`Default`, `First`, `Even`). An enum value has one name; there are no alias members.
- `OfficeAlignment` controls paragraph alignment, including logical edges and justification. Use `OfficeHorizontalAlignment` for the three physical positions of a shape selection, table or list marker. Table options use `ColumnAlignment` to append a column setting. PDF table placement uses `Alignment`. `OfficeTabAlignment` includes decimal stops. A character-delimited stop or a native tab mode such as Word's bar tab keeps its own vocabulary.
- RTF paragraph frames and table rows use the same horizontal and vertical anchor and position enums. Their writers select the control word for each context. Use `RtfBorderStyle` for character, paragraph, cell and row borders.
- A nullable fluent setter accepts both a value and a reset. A child configuration callback must work on a fresh options object. For values that require constructor arguments or a caller-owned instance, expose the value setter alone.
- Format-only concepts keep a format prefix: `ExcelTableStyle`, `WordBreakType`.
- Shared options follow the same rule: `OfficeTableOptions`, `OfficeChartOptions`, `OfficeTextSearchOptions`.
- Enums that are not flags have singular names. `[Flags]` enums have plural names (`ReportOutputs`, `ExcelFormulaStates`) and a `None = 0` member, unless they copy a file-format value name or read naturally as a set (`OfficeFontStyle`, `*Content`).
- Members are spelled the .NET way: `Canceled`, `Auto`, two-letter acronyms in capitals (`OfficeAIRequest`) and longer ones in Pascal case (`IoError`, `MdpPermissionLevel`). A 1-based page index is `PageNumber`; boolean style flags are adjectives (`Bold`, `Italic`). Path parameters are named `path`.
- Lifecycle options share Core base types: `OfficeCreateOptions`, `OfficeLoadOptions`, `OfficeDocumentAccessMode` and `OfficeDocumentPersistenceMode`.
- Default and maximum policy limits (`DefaultMaxOutputBytes`, `DefaultMaxRasterPixels`) are static read-only properties, so a later release can change them without recompiling callers. Limits a file format fixes (`ExcelA1.MaxRows`, `ExcelCell.MaxTextLength`) stay constants, as do limits a public method uses as a default parameter value.
- An option that behaves differently once the caller sets it records the assignment; it never compares the value with the default.

### Drawing and text vocabulary

Shapes, connectors, text boxes and their options use the same member names in every format:

| Concept | Members |
| --- | --- |
| Shape kind | `ShapeType : OfficePresetShapeType` |
| Fill | `FillColor : OfficeColor?`, or `Fill : OfficeShapeFill?` for gradient, pattern, picture or `OfficeShapeFill.None` |
| Outline | `StrokeColor`, `StrokeWidth : OfficeLength`, `StrokeDashStyle : OfficeStrokeDashStyle` |
| Line ends | `StartArrow`, `EndArrow` (and `StartArrowSize`, `EndArrowSize`) |
| Transparency | `FillOpacity`, `StrokeOpacity`, `Opacity : double?`, from 0 (transparent) to 1 (opaque) |
| Orientation | `Rotation : double`, clockwise degrees; `HorizontalFlip`, `VerticalFlip` |
| Position | `Left`, `Top`, `Width`, `Height` in `OfficeLength`, or an `OfficeRect` |

Text and tables share another set:

| Concept | Members |
| --- | --- |
| Paragraph | `Alignment : OfficeAlignment?`, `SpacingBefore`, `SpacingAfter`, `IndentStart`, `IndentEnd`, `FirstLineIndent` (negative hangs the first line), `HangingIndent` where the format has one, `LineSpacing : OfficeLineSpacing?`, `RightToLeft : bool?` |
| Font | `FontFamily`, `FontSize`, `Bold`, `Italic`, `Color : OfficeColor?` |
| Page | `Margins` with `Top`, `Bottom`, `Left`, `Right` |
| Run | `Underline : bool` with `UnderlineStyle : OfficeTextDecorationStyle?`, `Strikethrough` with `StrikethroughStyle`, `Baseline : OfficeTextBaseline?`, `Capitalization : OfficeCapitalization?`, `CharacterSpacing` |
| Cell | `FillColor`, `PaddingTop`, `PaddingRight`, `PaddingBottom`, `PaddingLeft` |
| Table | `FirstRow`, `LastRow`, `FirstColumn`, `LastColumn`, `BandedRows`, `BandedColumns`, `RepeatHeaderRow`, `AddRow(int? index = null, values)`, `AddColumn(int? index = null, values)`, `MergeCells(row, column, rowSpan, columnSpan, keepContent)` |
| Find and replace | `ReplaceAll(text, replacement, OfficeTextSearchOptions? options = null)` returns the number of replacements |

### Images

- A live image returns its payload with `ToBytes()` (a copy) and `OpenRead()`. A read-only snapshot exposes `Bytes`. The media type is `ContentType`, the size `long Length`, and the format `OfficeImageFormat`.
- Other binary payloads follow the same rule: an editable one, such as an RTF object, OLE object or embedded font, has `ToBytes()`, `OpenRead()`, `Length` and `ReplaceData(bytes)`; images keep `ReplaceImage`. There are no `GetBytes()`, `ToArray()`, `GetData()`, `ReadBytes()` or `Content` byte members. A read-only one, such as `ArchiveEntryData`, `EpubResource` or `OfficeFontFace`, has `Bytes`. A type that mirrors a record of a file format keeps the record's field names, as `TnefAttribute` does with `Level`, `Tag` and `Data`.
- Every image, chart and visual type and options carries the accessibility trio: `AltText` (the description), `AltTextTitle` (the accessible title, separate because a chart's `Title` is its visible title) and `bool Decorative`.
- Crop has one model: `OfficeImageSourceCrop`, edge fractions of the source image, exposed as `Crop { get; set; }`. Its default value means no crop.

```csharp
WordImage logo = doc.AddParagraph().AddImage("logo.png");
logo.AltText = "Northwind logo";
logo.Crop = new OfficeImageSourceCrop(left: 0.1, top: 0, right: 0.1, bottom: 0);
byte[] png = logo.ToBytes();
```

### Charts

- `OfficeChartData` and `OfficeSeries` carry the data; `OfficeChartOptions` carries the title, legend, axis titles and the accessibility trio, plus `IncludeDataSummary`.
- Series and point indexes are zero-based `int` positions in plot order in every format.
- Data labels are described by `OfficeChartDataLabelTemplate` (`ShowValue`, `ShowCategoryName`, `ShowSeriesName`, `ShowLegendKey`, `ShowPercent`, `ShowBubbleSize`, `Position`, `NumberFormat`, `Separator`).
- `OfficeChartStyle` and `OfficeChartLayout` set rendering defaults through `OfficeChartRenderOptions`, so Word, Excel and PowerPoint image and PDF export draw charts the same way.

### Results and diagnostics

- Failures (unreadable input, I/O, invalid arguments) always throw in C# and write errors in PowerShell.
- Converting to another format reports loss and continues; `LossPolicy = OfficeLossPolicy.Fail` turns loss into an error. Mailbox exports and conversions follow this rule. Writing or converting to PST is the exception and fails on loss by default, because the result usually replaces the source.
- A file conversion that finishes but cannot publish its output, for example because the file exists under `OfficeFileConflictPolicy.Fail`, throws `OfficeConversionException` with the finished report and the `IOException` as its inner exception.
- An export that writes one file per item into a directory keeps the items it already wrote when it throws for a loss or a limit. An export to one file or one new mailbox tree publishes nothing.
- Saving a document in its own format fails if content would be lost; `LossPolicy = OfficeLossPolicy.Report` accepts the loss explicitly. RTF is the exception: its saves default to `Report`, because files from other programs often hold destinations the model does not represent.
- Loading a file fails the same way in every format: `OfficeInvalidFileException` for a damaged file or one of another format, `OfficePasswordException` for a missing or wrong password or recipient certificate, `OfficeLimitExceededException` for a configured limit, `OfficePackageSecurityException` for content that a security policy refuses, and `NotSupportedException` for a valid file that uses something OfficeIMO cannot read. All but the last carry the format or the rule, so nobody has to read message text. Text formats that report a line and column, such as CSV, RTF, YAML and TOML, keep their own syntax errors. An in-memory model that cannot be written throws `InvalidOperationException` or a subclass of it.
- Reading a number with a fraction as an integer is a failed conversion, not a rounding. A date without a zone has no `DateTimeKind`, whether it comes from a date cell or from text; text ending in `Z` reads as UTC.
- Every limit a caller can set, through an options property or a method parameter, throws `OfficeLimitExceededException` when it is exceeded, in load, edit, conversion, export and write alike. `Owner` comes from `OfficeLimitOwners` where the component is listed and `LimitName` is the name of the public option or parameter. Limits nobody can change, format limits such as the CAB folder size or a ZIP without Zip64, malformed declared lengths, and work budgets without a public setting keep the exception of the failure they describe, usually `InvalidDataException`. Where the PDF engine does report a fixed work budget as a limit, `LimitName` is a stable name that matches no option. Code that recovers from a limit, or reports it as a finding, catches this type by name: it derives from `IOException`, so a filter for `InvalidDataException` misses it and a handler for I/O failures catches it.
- `OfficeConversionReport` is the report type: source and target, output path, items written, elapsed time, and a list of `OfficeDiagnostic`.
- Every public diagnostic type implements `IOfficeDiagnostic` (`Code`, `Severity`, `Message`), so a host can log, filter or count diagnostics from any format the same way. Format diagnostics add their own location and detail members.
- `OfficeDiagnostic` has `Code`, `Severity`, `Message`, `Location`, `Format` and `LossKind`. Codes come from one catalog in Core, one code per event, so a flattened 3-D chart is `chart-flattened` in Word, Excel and PowerPoint alike and the format is in `Format`.
- There is one severity enum, `OfficeDiagnosticSeverity { Information, Warning, Error }`. Format diagnostics, OCR included, use it. Findings that can also be undecided use an outcome enum instead (`PdfProductionFindingOutcome`, `PdfAccessibilityFindingOutcome`), because "needs review" is not a severity.
- `report.HasLoss`, `report.ThrowIfLoss()` and the `LossPolicy` of the options are the only loss controls.
- A type named `*Result` carries a value and its diagnostics. The report of a conversion or save derives from `OfficeConversionReport`. A report that describes a document, such as `PdfAccessibilityReport` or `WordReviewReport`, is also named `*Report` and does not derive from it. Read-only snapshots end in `Info`.
- Results, reports, summaries and diagnostics describe what happened, so callers cannot change them: their properties are get-only, `init` or `internal set`. Read-only snapshots whose members are all set internally have no public constructor. Two payloads are exceptions because the pipeline edits them after a provider returns them: the reader's `OfficeDocumentReadResult` envelope, which processors return an edited copy of, and the `OcrResult` and `OcrTextSpan` that OCR engines return and the OCR runner normalizes and bounds.
- Options carry settings, never output. Diagnostics raised during a call come back on the result or report, or go to a caller callback (`Action<T>`), not into a collection placed on the options.
- `ToJson` has three meanings, one per kind of object: on data documents it returns a `JsonNode` (`YamlDocument.ToJson()`); on reports and catalogs it returns a JSON string; `ToJsonData()` returns Core `OfficeIMO.Json.JsonData`, the shape schema validation reads.
- PowerShell errors use the diagnostic code as the error ID, so `FullyQualifiedErrorId` starts with the same code the C# report carries; PowerShell appends the implementing cmdlet type after the comma, as it does for every binary cmdlet.

## C# rules

### Entry points

Every document type, PDF included, has the same shape:

```csharp
using var doc = WordDocument.Create();                          // in memory
using var doc = WordDocument.Create("Report.docx", options);
using var doc = WordDocument.Load("Report.docx", options);
await using var doc = await WordDocument.LoadAsync(stream, options, cancellationToken);
using var pdf = PdfDocument.Load(bytes);                        // ReadOnlyMemory<byte>
var md = MarkdownDocument.Parse(text, options, cancellationToken);

doc.Save();                  // to the path it was created or loaded with
doc.Save("Copy.docx");
await doc.SaveAsync(stream);
byte[] bytes = doc.ToBytes();
```

- The document type is `{Format}Document` in every format: `WordDocument`, `ExcelDocument`, `PowerPointDocument`, `PdfDocument`, `MarkdownDocument`, `VisioDocument`, `ProjectDocument`, `RtfDocument`, `EpubDocument`, `JupyterDocument`. `OneNoteNotebook` and `EmailMailbox` follow the same shape.
- `Create(options)`, `Create(path, options)` and `Create(stream, options)` take no cancellation token. Format parameters such as title, language, version, page size or product ID live on the options.
- Every `Create` overload takes the format's `{Format}CreateOptions` as its last parameter, also when the format has nothing to choose yet, so a setting can be added later without another overload. There is no parameterless `Create()` next to it. Create options derive from `OfficeCreateOptions` only when the document honors its `PersistenceMode`; a format that cannot save on dispose does not inherit a setting it would ignore.
- A factory that binds a path also accepts a stream with the same creation options. A bound stream stays open and supports replacing the complete document. For a one-time export to a non-seekable destination, use the format's `Save(stream)` where supported. Content-only factories, such as MHTML creation from HTML text, have no path to bind.
- `Load` has one overload per source: path, `Stream`, and at most one in-memory overload, `Load(ReadOnlyMemory<byte> bytes, options = null, cancellationToken = default)`; `byte[]` converts to it implicitly. `LoadAsync` covers path and stream. Text formats add `Parse(string text, options = null, cancellationToken = default)`. There is no `Uri` overload: download the file first and load the stream or bytes, so the network policy (hosts, proxies, credentials, private addresses) stays with the caller.
- `Save`, `SaveAsync` and `ToBytes` write the document's own format. Conversions use `To{Target}` and `SaveAs{Target}` (see [Conversion](#conversion)).
- Every public `Save` and `SaveAsync` returns `OfficeConversionReport` or a type derived from it, including saves of a payload taken out of a document (an image, an embedded file, a VBA project), a raster, and settings or run logs stored as JSON.
- An operation on an existing document takes the open document, never the file's bytes, path or stream together with a second load options object: `pdf.Proof.CompareVisual(other)`, not `Compare(bytes, otherBytes, options, readOptions, otherReadOptions)`. The document already carries the options it was loaded with. Methods that produce a new document from a result, such as `ToDocument(loadOptions)`, keep their load options.
- Streaming writers and readers are created on the document type: `{Format}Document.CreateWriter(path or stream, {Format}WriterOptions? options = null)` and `{Format}Document.OpenReader(path or stream, {Format}ReaderOptions? options = null, cancellationToken)`. `LeaveOpen`, `Theme`, buffer size, append mode and the file format variant are properties of the options, never extra parameters. A type that writes several container formats keeps the format as an argument (`ArchiveWriter.Create(stream, ArchiveFormat.Zip, options)`). A mailbox file is the exception: `EmailMailbox.ReadMessages` returns the messages as a plain sequence and `EmailMailbox.WriteMessages` takes one, because an mbox file is nothing but messages in a row. `foreach`, LINQ and `yield return` cover both directions, and a reader object would add only a loop around them.
- OfficeIMO never closes a stream or text writer the caller passed in, unless asked to. `Load(stream)`, `Save(stream)`, `Create(stream)`, readers, writers and compression streams all leave it open when they finish or are disposed. Options that have `LeaveOpen` default it to `true`; setting it to `false` hands the stream to the reader or writer. Path overloads own the file they open and close it.
- The cancellation token is always the last argument of the call and never a property of an options object, because options are reused between calls and a token belongs to one.
- A public method that returns `Task` or `ValueTask` ends in `Async`, so a call that has to be awaited never looks like its synchronous counterpart.
- Document types have no public constructors; `Create`, `Load` and `Parse` are the entry points.
- Every document type implements `IDisposable`, doing nothing where there is nothing to release, so `using` works the same for every format. A document that can save on dispose also implements `IAsyncDisposable`.
- Every document type implements `IOfficeDocument` (`Format` and `IDisposable`). Cross-format helpers that take an open document, such as `OfficeDocument.Inspect(IOfficeDocument)` and `OfficeDocument.InspectAccessibility(IOfficeDocument)`, take that interface, never `object`.
- Static inspection is on the document as `Inspect()`, plus `OfficeDocument.Inspect(path)` for any format.
- Four formats keep a second type next to `{Format}Document`, because reading and editing need different models there. `EpubDocument` is the bounded, read-only view of an e-book; `EpubPublication` is the editable package that importers produce. `HtmlDocument` (in `OfficeIMO.Html.Dom`) is the DOM; `HtmlConversionDocument` is the parsed source that conversions start from (`HtmlConversionDocument.Parse(html).ToWord()`), with the DOM at `HtmlConversionDocument.Parse(html).Document` and `FromDocument` for a DOM you already have. `IWorkDocument` reads and natively edits Pages, Numbers and Keynote packages (`IWorkDocument.Load(path).ReadKeynote()`, `BeginEdit()`), while `IWorkPagesDocument`, `IWorkNumbersDocument` and `IWorkKeynoteDocument` create new packages. Each type has its own `Load` with the same shape as every other format.
- `JupyterImporter` is the one importer type: it loads notebooks from foreign formats (`JupyterImporter.Load(path, JupyterImportFormat.JupytextPercent)`), which `JupyterDocument.Load` cannot detect from content.

### Options

- Options are `{Format}CreateOptions`, `{Format}LoadOptions` and `{Format}SaveOptions`. Conversions use `{Source}{Target}ExportOptions` (`WordPdfExportOptions`). Streaming reader and writer objects use `{Format}ReaderOptions` and `{Format}WriterOptions`. Loading text through `Parse` uses the same `{Format}LoadOptions` as `Load`; there are no `Read`, `Open`, `Parse` or `Parser` options for a document load. Options for one method of a type are named `{Type}{Operation}Options` (`EmailStoreItemReadOptions`).
- Options types have a parameterless constructor and settable properties. There are no constructor-only or `init`-only options, and no static `Default` instance to share.
- An options type may group related settings in a nested options object (`HtmlLoadOptions.NormalizationOptions`, `OfficeImageExportOptions.RasterEncoding`). There is no options class whose only job is to wrap another.
- Every load options type is bounded by default. Where the normal defaults allow more than is safe for files from outside, such as following external content or reading larger inputs, the type also has a static `UntrustedDefaults` with tighter settings.
- Every export, conversion, render and save options type derives from `OfficeOutputOptions`, which carries `LossPolicy`, `FileConflict`, `Culture`, `Progress`, `MaxOutputBytes` and `OnReport`. Two kinds of options write no output of their own, so they carry no output policy: settings for drawing one visual or raster in memory (`OfficeChartRenderOptions`, `OfficeInkRenderOptions`, `OfficeMathRenderOptions`, `DjVuRenderOptions`, `OfficeIccRasterConversionOptions`), and route settings passed inside `OfficeConversionOptions.RouteOptions` (`OfficeReportExportOptions` and other `IOfficeConversionRouteOptions`), where the outer conversion options apply.
- `OnReport` (`Action<OfficeConversionReport>?`) is declared once on Core `OfficeLoadOptions` and directly on load options that do not derive from it. It is called once per call, also when nothing was lost, and before a refused loss throws. `Save` and `SaveAs{Target}` return the report and do not call it. An options group nested in another reports through the outer call.

### Limits

- Every `{Format}LoadOptions` has `public long MaxInputBytes { get; set; }` directly on it: non-nullable, with a bounded default. Other format limits may sit in a nested limits object.
- `Max*` and `Min*` name limits (`MaxInputBytes`, `MaxRasterPixels`, `MaxOutputs`). `Maximum*` and `Minimum*` name bounds of the domain itself (`MaximumValue` of a sparkline axis).
- A text input limit is `MaxInputCharacters`; the XML reader limit is `MaxXmlCharacters`.
- Page selection on options is an `OfficePageSelector?` named `PageSelector`. Options that select pages for a stamp or overlay call it `TargetPages`; options comparing two documents use `ExpectedPages` and `ActualPages`. Read-only results report pages as `IReadOnlyList<int>`.

### Authoring

There is one authoring model per format: the object model. Useful builder features are methods or options on it.

- `Add*` methods return the created object: `ExcelSheet.AddTable` returns `ExcelTable`, `AddImage` returns the image, `AddChart` returns the chart.
- One verb per concept: `AddImage` everywhere. A link is added with `AddHyperlink` and a link target is held by a `Hyperlink` property. A string link is a URL in every format; Word's internal link is `AddBookmarkLink(text, bookmarkName)`, as in PDF.
- Content added at a position uses the same `Add*` method with an optional zero-based `int? index = null` (`AddParagraph(paragraph, index)`, `AddRow(index, values)`, `AddSlide(slide, index)`); there is no `Insert*` next to an `Add*`. Methods that shift existing content, such as Excel's `InsertRows`, keep `Insert`.
- Child collections are `IReadOnlyList<T>`. Content is added and removed through `Add*` and `Remove*` on the parent, so a collection never bypasses validation. Keyed values are an `IReadOnlyDictionary<TKey, TValue>` changed through `Set*` and `Remove*`. A list of plain values (strings, numbers, days) is an `IReadOnlyList<T>` whose setter copies the list it is given.
- Document properties live in one type per format, `{Format}DocumentProperties`, exposed as `Properties`. The same concept has the same name in every format: `Title`, `Author`, `Subject`, `Description`, `Keywords`, `Category`, `LastModifiedBy`, `Created`, `Modified` and `LastPrinted` (`DateTimeOffset?`). Format-only fields keep their own names.
- Editable model types never end in `Info`, which marks read-only snapshots. Their values are typed: enums instead of strings, `OfficeColor` instead of ARGB or hex strings, `OfficeLength` instead of raw units.
- Word, Excel and PowerPoint share one VBA surface: `HasVbaProject`, `GetVbaProject(options)` returning an editable `OfficeVbaProject`, `SetVbaProject(project, options)`, `GetVbaProjectBytes()`, `SetVbaProjectBytes(bytes or stream)`, `RemoveVbaProject()` and `InspectVbaProject()`. Reading never runs macro code.
- Properties expose live model objects (`doc.Sections`, `presentation.Slides`). A parameterless `Get*()` method computes or parses something and returns an `*Info` snapshot or a new list.
- Edits change the document in place in every format, PDF included. `pdf.Pages.Remove(OfficePageSelector.From(2)); pdf.Save();` removes the page from the saved file; a failed edit leaves the document unchanged. Operations that produce another document, such as `Pages.Extract`, splitting and imposition, return the new document.
- PDF edit methods take one-based page numbers through `OfficePageSelector`, matching how readers number pages, while the `Pages` list and its indexer are zero-based like every .NET list.
- Typed data in, styled output out, the same in Word, Excel and PowerPoint:

```csharp
doc.AddTable(rows);                                         // IEnumerable<T>, columns from properties
doc.AddChart(OfficeChartType.Line, OfficeChartData.From(trend, t => t.Week,
    OfficeSeries.From(trend, t => t.Complete, "Complete")));
doc.AddChart(OfficeChartType.ColumnClustered,
    OfficeChartData.From(trend, nameof(Trend.Week), nameof(Trend.Revenue), nameof(Trend.Margin)));
```

  Series values accept any numeric type, and series names come from the property name or are given explicitly.
- Excel's report builder stays, reached through `sheet.Report()` (`ExcelReportBuilder`), because it is a real feature (titled sections, KPI rows, legends) rather than a second way to write cells.

### Large workbooks

The object model keeps the whole workbook editable until `Save()`. Very large exports use an explicit streaming writer instead, which writes rows as they arrive and returns no live table:

```csharp
using var writer = ExcelDocument.CreateWriter("Big.xlsx", new ExcelWriterOptions { CreateTable = true, Theme = OfficeTheme.Modern });
writer.WriteTable("Events", events);   // IEnumerable<T>, bounded memory; WriteTableAsync takes IAsyncEnumerable<T>
```

`Export-OfficeExcel` uses the streaming writer whenever it creates the whole file, and the object model when it appends to an existing workbook.

### Conversion

Two forms, the same in every format, always called on the source document:

| Form | Meaning | Example |
| --- | --- | --- |
| `SaveAs{Target}(path or stream, options, cancellationToken)` | Write the target file; returns `OfficeConversionReport` | `doc.SaveAsPdf("Report.pdf")` |
| `To{Target}(options, cancellationToken)` | Return the target document model in memory | `MarkdownDocument md = doc.ToMarkdown();` |

- Converting into a format is a conversion from the source: `MarkdownDocument.Parse(text).ToWord()`, `HtmlConversionDocument.Parse(html).ToWord()`. There are no static `From…` factories on the target.
- There is one method per form and target, with no throwing and `…Result` pairs.
- `To{Target}` and `Load` return the plain value and deliver the report through `OnReport`. No public method has an `out OfficeConversionReport` parameter. Async forms (`To{Target}Async`) return `Task<OfficeConversionResult<T>>`, which carries the value and the report, and do not call `OnReport`.
- `ToHtml()` returns a string. HTML is the one target whose model users rarely want; `HtmlConversionDocument.Parse(html).Document` gives the DOM when needed.
- Text serializers that are not conversions to another document keep their own names: `BibliographyDocument.ToText(options)` writes the citation style the options select, and `ProjectDocument.ToXml(options)` returns MSPDI XML.
- What `To{Format}` returns depends on the target, by one rule. When OfficeIMO has a document model for the target, `To{Format}` returns that model (`ToWord()`, `ToMarkdown()`, `ToPdf()`, `ToExcel()`). When the target is text that users rarely edit as a model, it returns the text (`ToHtml()`, `ToSvg()`). When the target is the document's own file format and that format is text, it returns the text in that format (`AdfDocument.ToJson()`, `ProjectDocument.ToXml()`); binary formats return their own file through `ToBytes()`. `ToJson()` on a data document that is not itself JSON follows [Results and diagnostics](#results-and-diagnostics).
- Structured data converts through `DataConversion.Convert(input, source, output, target)` in `OfficeIMO.Data.Conversions`, the hub described under [Packages](#packages); the path-based `Convert` stays there because the hub sits below `OfficeConverter`.

### Images

Raster and vector export is part of the document, not a separate exporter:

| Call | Returns |
| --- | --- |
| `page.ToImage(options)`, `slide.ToImage(options)`, `sheet.ToImage(options)`, `chart.ToImage(options)` | `OfficeImageExportResult` |
| `doc.ToImages(options)` | `IReadOnlyList<OfficeImageExportResult>` |
| `doc.SaveAsImages(folder, options)` | `OfficeConversionReport`; writes each image as it is rendered, so nothing is retained |
| `item.SaveAsImage(path or stream, options)` | `OfficeConversionReport` |
| `ToImageAsync`, `ToImagesAsync` | `Task<OfficeConversionResult<T>>` |
| `SaveAsImagesAsync` | `Task<OfficeConversionReport>` |

Options derive from `OfficeImageExportOptions` (`WordImageExportOptions`, `ExcelImageExportOptions`, `PowerPointImageExportOptions`, `PdfImageExportOptions`), whose `PageSelector` picks pages, slides or sheets. There are no consumer-callback overloads; `SaveAsImages` is the route that keeps memory flat. Word page images come from `OfficeIMO.Word.Pdf`, because Word paginates through the PDF layout engine.

### Batches and workflows

`OfficeConverter` is the file-to-file and batch entry point. Studio and the CLI save jobs as the same `OfficeBatchOptions`.

```csharp
OfficeConversionReport report = OfficeConverter.Convert("In.docx", "Out.pdf");

OfficeBatchReport batch = await OfficeConverter.ConvertBatchAsync(
    OfficeBatchOptions.ForFiles(Directory.EnumerateFiles("Reports", "*.docx"), "Pdf", OfficeDocumentFormat.Pdf)
        with { MaxParallelism = 8, ResumeFrom = "Pdf/.officeimo-batch.json" });
```

`OfficeIMO.Workflows` adds routes rather than a second converter. `OfficeWorkflow.RegisterConversions()` registers its engines with `OfficeConverter`, so `OfficeConverter.Convert` and `ConvertBatchAsync` reach them too. A workflow's Convert step runs through the same route table: front-door and pair routes go through `OfficeConverter.ConvertAsync`, with the workflow's limits applied to the load options it builds.

### Packages

Package boundaries follow principle 7.

- A format package (`OfficeIMO.Word`, `OfficeIMO.Excel`, `OfficeIMO.PowerPoint`, `OfficeIMO.Pdf`, …) depends only on Core and the format's own third-party library where it has one (AngleSharp for HTML). Project's native reader also uses `OfficeIMO.Rtf` for the RTF task notes carried inside MPP files.
- Conversions live in adapter packages named `OfficeIMO.{Source}.{Target}`: `OfficeIMO.Word.Pdf`, `OfficeIMO.Excel.Pdf`, `OfficeIMO.PowerPoint.Pdf`, `OfficeIMO.Word.Markdown`, `OfficeIMO.Word.Html`, `OfficeIMO.Email.Pdf`. Each brings only the two engines it joins, and an adapter that writes PDF also hosts that format's image export when it renders through the PDF layout.
- Reconstruction from PDF (PDF to Word, Excel or PowerPoint) lives in `OfficeIMO.Pdf.Word`, `OfficeIMO.Pdf.Excel` and `OfficeIMO.Pdf.PowerPoint`.
- Adapters do not chain through a third format: Markdown to Word does not need HTML.
- Structured-data formats are the one exception to pairwise adapters. JSON, JSON Lines, YAML, XML and CSV are small text engines, so their conversions share one hub, `OfficeIMO.Data.Conversions`, instead of about thirty `{Source}.{Target}` packages that would repeat one mapping. Heavy engines stay behind their own adapter: worksheets use `OfficeIMO.Data.Conversions.Excel`. The [structured-data conversions design](officeimo.data-conversions-design.md) owns the mapping.
- Excel and PowerPoint image export stays in their format packages, whose renderers draw with Core's drawing types.
- The `OfficeIMO` package is the front door. It references Word, Excel, PowerPoint, PDF and Markdown, the adapters between them, `OfficeConverter` and Reader with its format handlers. `dotnet add package OfficeIMO` is the first line of the README.
- Libraries target `netstandard2.0` and `net10.0`, plus `net472` when built on Windows. This includes the `OfficeIMO` front door, `OfficeConverter`, the batch engine and `OfficeIMO.Workflows`, so .NET Framework applications and Windows PowerShell 5.1 get the same conversion routes as modern .NET. A route whose engine is modern-only is registered only on the frameworks that engine supports. Hosts and packages built on modern-only dependencies (Tool, AI, Odbc, Studio, Data.Arrow) target `net10.0` only.
- The `net10.0` build of every library runs the trimming and NativeAOT analyzers and declares `IsAotCompatible`. The `netstandard2.0` and `net472` builds keep a test run on .NET Framework on Windows.

### Naming

- Format types start with the format: `WordTable`, `ExcelTable`, `PowerPointTable`, `PdfTable`. Markdown syntax-tree node types (`HeadingBlock`, `ParagraphBlock`) are the exception; the `OfficeIMO.Markdown` namespace already qualifies them.
- Options end in `Options`, value-plus-diagnostics types in `Result`, conversion, inspection and validation reports in `Report`, read-only snapshots in `Info`.
- `Parse` parameters are named `text`.
- A `Try*` method returns `bool` and hands its value through an `out` parameter; it never signals failure by returning `null`.
- Public collections and return values use named types, not tuples, and read-only interfaces (`IReadOnlyList<T>`), not arrays.

### Visibility

A type or member stays public only when it is part of the documented user API: it appears in a README, guide or example, or it is an options, result or model type of something that does. Cross-package plumbing between OfficeIMO's own assemblies uses `InternalsVisibleTo` or shared source, never public API.

Every library package carries `PublicAPI.Shipped.txt` and `PublicAPI.Unshipped.txt` baselines, so new public surface is a deliberate, reviewed change. A breaking change is recorded in `Build/ApiMap/<major.minor>/<area>.json`, which generates the [upgrade guide](Migration/4.0/README.md).

## PowerShell rules

### Command names

- `Verb-Office{Format}{Noun}` for format commands, with approved verbs only. Format names are `Word`, `Excel`, `PowerPoint`, `Pdf`, `Markdown`, `Visio`, `Html`, `Rtf`, `OpenDocument`, `Csv`, `Email`, `Project`, `Access`, `Epub`, `OneNote`, `IWork`, `Jupyter`, `Yaml`, `Toml`, `AsciiDoc`, `Latex`, `Confluence`, `Archive` and `Browser`.
- `Verb-OfficeDocument{Noun}` for commands that work on any supported format.
- Every command keeps the `Office` prefix, so PSWriteOffice never collides with another module's `Word` or `Excel` commands.
- A `Test-` command never changes a file. Changes go through `Repair-`, `Set-` or `Update-`. A `Get-` command never writes a file; extraction to disk is `Export-` or `Expand-`.
- Internal or diagnostic concepts are not separate commands; they are parameters or properties of the commands they serve.

### Cross-format commands

These cover most everyday jobs for every supported format:

| Command | Job |
| --- | --- |
| `Convert-OfficeDocument -Path -To -OutputPath` | Convert one file or a batch between document formats |
| `Read-OfficeDocument -Path` | Text, tables, chunks and structure for search and AI ingestion |
| `Search-OfficeDocument -Path -Pattern` | Find content across mixed files and folders. `-Pattern` is a regular expression, with `-SimpleMatch` and `-CaseSensitive`, as in `Select-String` |
| `Get-OfficeDocumentInfo -Path` | Metadata, page and sheet counts, protection, features in use |
| `Export-OfficeDocumentImage -Path -OutputDirectory` | Render pages, slides or sheets to PNG, JPEG or SVG |
| `Export-OfficeDocumentAsset -Path -OutputDirectory` | Extract embedded images and attachments |
| `Test-OfficeDocument` / `Repair-OfficeDocument` | Validate, then fix |
| `Protect-OfficeDocument` / `Unprotect-OfficeDocument` | Passwords and restrictions, PDF included |
| `Compare-OfficeDocument`, `Merge-OfficeDocument`, `Split-OfficeDocument` | Version comparison, combining and splitting for the formats that support them |

`Convert-OfficeDocument` writes one report per file to the pipeline as each finishes, runs in parallel with `-ThrottleLimit`, continues an interrupted batch with `-Resume`, and stores the reports in the variable named by `-ReportVariable`. Format-specific settings go through `-Options`.

Some commands are not file conversions, and they keep their own verbs:

- **Object-to-text conversions** follow PowerShell's `ConvertTo-Html` / `ConvertTo-Json` pattern: `ConvertTo-OfficeMarkdown` (objects to a Markdown table), `ConvertTo-OfficeCsv`, `ConvertTo-OfficeYaml` and `ConvertTo-OfficeToml`.
- **PDF transforms** use matching verbs: `Optimize-OfficePdf` (size and sanitization), `Remove-OfficePdfContent` (permanent redaction of text, patterns or areas), and `Update-OfficePdf` (flatten forms and annotations, add a searchable OCR text layer).

### Document lifecycle

Authoring commands share this lifecycle. The available operations depend on the format and the resources the module tracks.

```powershell
New-Office{Format}   [-Path] [-Theme] [-Force] [{ content }]
Open-Office{Format}  -Path [-LoadOptions] [-Untrusted] [{ content }]
Save-Office{Format}  -Document [-Path] [-SaveOptions] [-NoClobber] [-AllowLoss] [-PassThru] [-ReportVariable]
Close-Office{Format} -Document
```

- With a content block, `New-` and `Open-` save and close when the block ends. They return nothing, or the file with `-PassThru`. If the block throws, nothing is saved, a partially written new file is removed, and the error propagates.
- Without a content block, they return the live document, which the script saves and closes. `New-` without a block does not need `-Path`; `Save-Office{Format} -Path` names the file later.
- `New-` refuses to replace an existing file unless `-Force` is given, like `New-Item`.
- `-Theme` restyles with a theme read from a name, object or file; `-Template` copies a document's content as the starting point. They are different jobs and can be combined.
- `-Untrusted` selects a distinct, stricter load profile when the format provides one. Jupyter already uses its bounded untrusted defaults. LaTeX starts from an existing document.
- `Open-` opens files; `Get-` reads content out of a document. Read-only formats (`IWork`, `OneNote`) have `Open-` and `Close-` only.
- `Save-` replaces an existing file by default and refuses with `-NoClobber`. It writes nothing to the pipeline; `-PassThru` returns the saved `FileInfo`, and `-ReportVariable` receives the save report.
- Where a writer can lose content, `Save-` refuses that loss unless `-AllowLoss` is given. `Save-OfficeRtf` saves and names what it left out in a warning, matching the RTF engine default. TOML writes the whole document. Neither command exposes `-AllowLoss`.
- `Close-` never saves. Pass the document explicitly. OneNote accepts `-Notebook` or `-Section`. Only `Close-OfficeWord -All` closes every Word document tracked by the module. Other formats require explicit handles so that closing one workflow cannot dispose another workflow's documents.
- `-Show` opens the saved file in its default application.

### Other command contracts

- **`-PassThru` on `Add-`** returns the element the command created, the same object the C# `Add*` method returns. In the PDF composition DSL, whose elements are not live objects, it returns the document.
- **`Test-`** returns the engine's result object. `-Quiet` returns only `$true` or `$false`.
- **`Update-Office{Format}Text -Pattern -Replacement [-SimpleMatch] [-CaseSensitive]`** treats `-Pattern` as a regular expression unless `-SimpleMatch` is given, and returns the number of replacements as `Int32`.
- **Table cells** are addressed with `-Table -Row -Column`, and merged with `-ColumnSpan` and `-RowSpan`. `Add-Office{Format}TableRow -Table -InputObject` appends rows.
- **Headers and footers** take `-Type` (`OfficeHeaderFooterKind`: `Default`, `First`, `Even`).

### Parameters

One name, one meaning, everywhere. The set below is fixed; a new command does not invent synonyms.

| Parameter | Meaning |
| --- | --- |
| `-Path` | The input file when the command reads one (`Open-`, `Import-`, `Read-`, `Search-`, `Convert-`, `Export-…Image`). Otherwise the file the command creates (`New-`, `Export-OfficeExcel`, `Save-` to a new name). Supports wildcards when it is an input |
| `-LiteralPath` | Input without wildcard expansion, in its own parameter set. Binds from the pipeline by property name through `PSPath` and `FullName`, as in `Get-Content` |
| `-OutputPath` | The output file when the command also has an input file. Never silently treated as a folder |
| `-OutputDirectory` | The output folder when a command writes several files |
| `-Document` | A live document from `New-`/`Open-` or the pipeline |
| `-InputObject` | Data rows for tables, charts and exports. An array is enumerated as rows, from the pipeline or as an argument |
| `-Sheet` | A worksheet by name (string), 1-based position (integer) or object. A sheet named `1` is selected with `-Sheet '1'` |
| `-Theme` | A built-in theme name, a theme object or a file whose theme is read |
| `-Style` / `-NoStyle` | The table style on table-creating `Add-` commands, or no style |
| `-TableStyle` | The table style on `Export-` commands, which create a table on the way (as `-TableName` names it) |
| `-Name` / `-Table` / `-TableName` | `-Name` names the object the command creates or gets. `-Table` refers to an existing table. `-TableName` names a table that a command creates on the way |
| `-AltText` / `-Title` | Accessible description and title of an image, chart or shape |
| `-Uri` | A remote image or resource |
| `-Link` / `-LinkBookmark` | A URL link (string), or a link to a bookmark inside the document |
| `-BackgroundColor` | Text highlight, cell shading or slide background (`OfficeColor`) |
| `-Left` / `-Top` / `-Width` / `-Height` | Position and size, as lengths. Excel places by `-Address` |
| `-Rotation` | Clockwise degrees |
| `-StrokeColor` / `-StrokeWidth` / `-StrokeDashStyle` / `-StartArrow` / `-EndArrow` | Shape and line outline |
| `-Row` / `-Column` / `-RowSpan` / `-ColumnSpan` | 1-based cell address and merge extent |
| `-Category` / `-Value` | The properties a chart reads from `-InputObject` |
| `-Property` | The columns a table or export takes from `-InputObject`, in this order. Without it, objects with a default display property set use that set, other objects use all their properties |
| `-Dpi` | Raster resolution of visual output |
| `-LoadOptions` / `-SaveOptions` / `-Options` | An options object, or a hashtable of its property names, converted to the type the command needs; unknown keys are errors. Explicit switches override it |
| `-Untrusted` | Open with the format's `UntrustedDefaults` |
| `-AllowLoss` | On a command that refuses loss by default: accept a save that leaves content out |
| `-FailOnLoss` | On a command that reports loss by default: refuse instead, before anything is written |
| `-ReportVariable` | Name of a variable that receives the report |
| `-Password` | `SecureString`. Argument transformation also accepts a plain string (with a warning) or a `PSCredential`, whose password is used |
| `-Culture` | Culture for parsing and formatting numbers and dates in data commands. Lengths and other parameters always parse invariantly |
| `-PassThru` | Return what was created or changed |
| `-Force` | Allow `New-` to replace an existing file |
| `-NoClobber` | Make `Save-`, `Export-` and `Convert-` refuse to replace an existing output. By default they replace it, like `Export-Csv` |
| `-SkipUpToDate` | Make `Convert-` skip an input whose output exists and is newer |
| `-Show` | Open the result in its default application |
| `Max…` | Limits, named as in C# (`-MaxInputBytes`, `-MaxFiles`) |

`Build/ApiMap/Test-ApiMap.ps1` rejects the names these replace: `-InputPath`, `-SourcePath`, `-FilePath`, `-SheetIndex`, `-SheetName`, `-Worksheet`, `-Presentation`, `-Workbook`, `-NoSave`, `-Destination`, `-OldValue`, `-NewValue`, `-OldText`, `-NewText`, `-Alt`, `-AlternativeText`, `-Overwrite`, and length parameters with a unit suffix.

Other rules:

- **One loss switch per command.** `Save-`, `New-` and `Open-` blocks write a document the caller expects back unchanged, so they refuse loss and offer `-AllowLoss`. `Convert-`, `Export-` and `Publish-` go to another format, where some loss is normal, so they report it and offer `-FailOnLoss`. `Export-OfficeCsv` and the mailbox migration commands write stored data and refuse. A command that does two jobs, such as `Open-OfficeJupyter` (import, then a content block that saves), has each switch for its own job.
- **`Export-` writes a file and nothing else.** `-PassThru` returns what was written: a `FileInfo`, or a record per item where the item says more, as `Export-OfficeDocumentImage` and `Export-OfficeDocumentAsset` do. A conversion report goes to `-ReportVariable`. Without an output path the content itself is the result (`Export-OfficePdfXfdf`), and an export to an online service returns the created document, because its address is known only from the result.
- **Positions are 1-based** everywhere: pages, slides, sheets, sections, table rows and columns, list items and insert positions, matching how Office numbers them.
- **Parameter sets instead of runtime checks.** Mutually exclusive inputs (`-Path` / `-LiteralPath` / `-Document`, `-Text` / content block) are parameter sets with a sensible default, so tab completion and `Get-Help` show only valid combinations.
- **Switches for on/off.** A shared base class reads `BoundParameters` to tell "not given" from `-Bold:$false`, so formatting can still be turned off explicitly. Defaults that are on are turned off with `-No{Feature}` switches (`-NoFreeze`, `-NoAutoFit`). Numeric and enum parameters keep their types.
- **Options objects** come from `New-Office{Format}{Purpose}Options` commands (`New-OfficeWordImageExportOptions`, `New-OfficeHtmlLoadOptions`), which give tab completion and help.
- **Lengths, colors and themes** use the shared Core types with argument transformation and tab completion. Every enum and style completes.
- **`-WhatIf` and `-Confirm`** cover file-system effects only: `New`, `Save`, `Export`, `Convert`, `Expand`, `Repair`, `Protect`, `Remove` of files. Commands that add or change content inside a document do not support them, so `New-OfficeWord -WhatIf { … }` builds nothing and writes nothing, without asking once per paragraph.

### The authoring DSL

The DSL is the same tree in every format, and shares names with C#. Inside a block, the commands write to the enclosing document, section, sheet or slide.

| Concept | Word | PowerPoint (inside a slide) | PDF | Markdown | Excel |
| --- | --- | --- | --- | --- | --- |
| Heading | `WordHeading` | `PowerPointSlide -Title` | `PdfHeading` | `MarkdownHeading` | — |
| Paragraph | `WordParagraph` | `PowerPointParagraph` | `PdfParagraph` | `MarkdownParagraph` | — |
| Styled text | `WordText` | `PowerPointText` | `PdfText` | `MarkdownText` | `ExcelText` (rich text inside a cell) |
| List | `WordList` / `WordListItem` | `PowerPointList` / `PowerPointListItem` | `PdfList` / `PdfListItem` | `MarkdownList` / `MarkdownListItem` | — |
| Table | `WordTable` | `PowerPointTable` | `PdfTable` | `MarkdownTable` | `ExcelTable` |
| Chart | `WordChart` | `PowerPointChart` | `PdfChart` | — | `ExcelChart` |
| Image | `WordImage` | `PowerPointImage` | `PdfImage` | `MarkdownImage` | `ExcelImage` |
| Header and footer | `WordHeader` / `WordFooter` | `PowerPointFooter` | `Set-OfficePdfHeader` / `Set-OfficePdfFooter` | — | `Set-OfficeExcelHeader` / `Set-OfficeExcelFooter` |
| Page number | `WordPageNumber` | `PowerPointSlideNumber` | `PdfPageNumber` | — | — |
| Speaker notes | — | `Set-OfficePowerPointNotes` | — | — | — |

- The same concept takes the same parameters in every format. `WordText`, `PowerPointText` and `PdfText` share `-Text`, `-Bold`, `-Italic`, `-Strikethrough`, `-Underline` (an `OfficeTextDecorationStyle`), `-Color`, `-BackgroundColor`, `-Font`, `-Size` and `-Link`; `MarkdownText` takes the subset Markdown can express. A list item takes `-Text` or a content block.
- Styled runs are written as child commands, never as hashtables of parallel arrays.
- Every DSL command has exactly one alias: the format prefix plus the noun, singular unless the Office term itself is plural. Every alias spells out the format name, PowerPoint included (`PowerPointSlide`, `PowerPointKpi`); no format is abbreviated.
- Aliases exist only for commands that add content inside a content block. Commands that set a property of the current document, sheet or slide are called by their full name inside a block, because their natural alias would read as adding a second one. That is why the Excel and PDF header and footer and the PowerPoint notes are `Set-` commands without aliases, while Word's `WordHeader` and `WordFooter` are `Add-OfficeWordHeader` and `Add-OfficeWordFooter`: a Word header is a part that the command creates for the section and page kind, and the block fills it.
- `Build/ApiMap/Test-ApiMap.ps1` rejects aliases without a format prefix and aliases that collide with commands in PowerShell itself.

### One command per job

Families of related operations are one command with parameter sets:

| Job | Command |
| --- | --- |
| Read worksheet rows | `Import-OfficeExcel` with `-Sheet`, `-Range` and `-Table` |
| Excel links | `Set-OfficeExcelHyperlink` with URL, internal-sheet and by-header sets |
| Excel validation | `Add-OfficeExcelValidation -Type List | WholeNumber | Decimal | Date | Time | TextLength | Formula` |
| Conditional formatting | `Add-OfficeExcelConditionalFormat` with rule, color-scale, data-bar and icon-set sets |
| Edit a PDF; read one | `Open-OfficePdf`; `Read-OfficeDocument` and `Get-OfficeDocumentInfo` |
| File conversion | `Convert-OfficeDocument`, with format-specific options through `-Options` |
| Page and slide images | `Export-OfficeDocumentImage` |
| CSV | `Import-OfficeCsv`, `Export-OfficeCsv` and `ConvertTo-OfficeCsv`, for formula-injection protection, typed columns and compressed files |
| Shapes | `Add-Office{Format}Shape -Type` |
| Deck planning | Theme layouts and automatic layout selection (see [PowerPoint](#powerpoint)) |

The command map in `Build/ApiMap/powershell/*.json` records every retired command with its replacement. It drives three things:

- the [4.0 upgrade guide](Migration/4.0/README.md);
- a test that every old command name has a recorded replacement;
- a hint when a script calls a retired command. The module registers a command-not-found handler, built from the map, that names the replacement.

### Output

- Every command declares `[OutputType]`, `void` included, and a test checks it against the `outputType` recorded in the command map.
- The module ships format views for every returned type: documents, paragraphs, tables, slides, sheets, reports, diagnostics, search hits and Reader chunks. Binary content such as `Bytes` never appears in default output.
- Batch commands write each result to the pipeline as it finishes, with `Write-Progress`. Parallel work runs on background tasks and hands results back to the pipeline thread, because PowerShell only accepts output and progress from there.
- Errors in a batch are non-terminating, carry the input as their target object and use proper error categories. Invalid arguments are terminating.

### Help

- Every command has at least two working examples: the smallest useful call and a realistic one. Examples are executed in tests, not only parsed.
- `about_PSWriteOffice` and one `about_PSWriteOffice_{Format}` topic per Tier 1 format explain the model, one page each.

### Platform support

- PSWriteOffice ships two payloads: `net10.0` for PowerShell 7.6 and later, and `net472` for Windows PowerShell 5.1. Import checks the edition and picks the payload.
- On PowerShell 7 the module loads its third-party dependencies (AngleSharp and others) in an isolated assembly load context, so they never clash with other modules. OfficeIMO's own assemblies load so that type names such as `[OfficeIMO.Word.WordDocument]` work in user scripts.
- Windows PowerShell 5.1 stays supported for the commands that work there. The manifest description and the README say what is missing on 5.1, and assembly resolution problems are reported through PowerShell's error stream, not the console.

## Visual quality

Visual quality is a release criterion, not polish.

### Defaults in every format

- The `Modern` theme is applied to new documents unless another is chosen.
- Charts use the theme palette, sans-serif text, light gridlines and no decorative borders.
- Tables use the theme table style: a header row, light banding, comfortable padding and right-aligned numbers.
- Text uses the theme type scale and spacing rhythm.

### PowerPoint

Creating a deck has to be as easy as creating a Word document, and the result has to look designed. Nobody should need coordinates to make a good slide.

There are three ways to make a deck, from least to most effort:

1. **From data, one line.** `$rows | Export-OfficePowerPoint -Path .\Review.pptx -Title 'Service review'` makes a title slide, then table slides (splitting long tables across slides) and optional chart slides from `-Category`/`-Value`.
2. **From an outline.** `Convert-OfficeDocument -Path .\Review.md -To PowerPoint` treats each `---` or top-level heading as a slide: headings become titles, lists become bullets, tables and images flow into place, and blockquotes become speaker notes.
3. **With the DSL**, for full control, still without coordinates.

Slides are built from theme layouts with designed placeholders:

| Layout | Use |
| --- | --- |
| `Title` | Cover slide: eyebrow, title, subtitle, date |
| `Section` | Section divider |
| `TitleAndContent` | Title with a list, table, chart or image |
| `TwoContent` / `Comparison` | Two side-by-side blocks, optionally with headings |
| `Kpi` | Two to six metrics with labels and change indicators |
| `Cards` | Three to six cards |
| `Process` | Three to six steps |
| `Quote`, `ImageFull`, `Closing` | Statement, full-bleed image and closing slides |
| `CaseStudy` | Challenge, approach and result with two or three metrics |
| `Logos` | A wall of four to twelve logos or product images |
| `Coverage` | A map or diagram with pinned locations |

- `-Layout` defaults to `Auto`, which chooses from the content: a title only gives a section slide; one list, table, chart or image gives `TitleAndContent`; two blocks give `TwoContent`; `PowerPointKpi` items give `Kpi`. The first slide of a deck uses `Title`.
- Content that is too long for a slide is handled rather than overflowing: lists shrink to the theme's minimum size, then continue on a new slide; tables split across slides with the header repeated.
- `-Left`, `-Top`, `-Width` and `-Height` remain for deliberate placement. They take lengths and can snap to the theme grid (`-Column 1 -Span 6`).
- Every slide in a deck is drawn by the same layout engine, so the deck shares one design. Corporate `.potx` templates supply their own layouts through `-Theme`, and `-TemplateLayout` picks one by name.

### Word, Excel and PDF

- Word: theme heading and body styles, a consistent heading hierarchy, a footer whose `Page N of M` stays on one line, and table and chart defaults from the theme.
- Excel: `Export-OfficeExcel` and `AddTable` produce a styled table with a frozen header, fitted columns and number formats inferred from the data. `-NoFreeze`, `-NoAutoFit` and `-NoStyle` turn each one off.
- PDF: the composition builder takes its fonts, colors, table style and spacing from the theme.

### Acceptance

Each built-in theme and layout is checked by eye on macOS and Windows in Microsoft Office, LibreOffice and OfficeIMO's own renderer, using the samples below. Reference renders are kept as evidence.

## Scale and performance

- `Export-OfficeExcel` and `ExcelDocument.CreateWriter` stream rows with bounded memory, so exporting a million rows does not hold the pipeline in memory.
- `Convert-OfficeDocument`, `Read-OfficeDocument` and `Search-OfficeDocument` process folders in parallel with `-ThrottleLimit`. `Convert-OfficeDocument -Resume` continues an interrupted batch.
- `SaveAsImages` and `Export-OfficeDocumentImage` write each image as it is rendered.
- Module import stays under one second on PowerShell 7. It measured 0.9 seconds on 26 October 2026 on an Apple silicon Mac.
- Timing and memory budgets are measured in the opt-in performance runs described in `AGENTS.md`, not in pull-request checks.

## What the result looks like

### PowerShell

```powershell
# Small: one line each
Get-Process | Export-OfficeExcel -Path .\Processes.xlsx -Show
Get-ChildItem .\Reports -Filter *.docx | Convert-OfficeDocument -To Pdf -OutputDirectory .\Pdf
Search-OfficeDocument -Path .\Contracts -Pattern 'termination'
Get-Service | Where-Object Status -eq Stopped | Export-OfficePowerPoint -Path .\Stopped.pptx -Title 'Stopped services'

# A themed report
New-OfficeWord -Path .\Status.docx -Theme Modern {
    WordHeading 'Northwind migration'
    WordParagraph {
        WordText 'Overall status: ' -Bold
        WordText 'On track' -Bold -Color Success
    }
    WordTable -InputObject $milestones {
        WordTableCondition { $_.Status -eq 'At risk' } -BackgroundColor Danger
    }
    WordChart -Type Line -InputObject $trend -Category Week -Value Complete -Title 'Completion by week'
    WordFooter { WordText 'Internal · Page '; WordPageNumber -IncludeTotal }
}

# A deck without coordinates or layout names
New-OfficePowerPoint -Path .\Review.pptx -Theme Boardroom {
    PowerPointSlide -Title 'Quarterly business review' -Subtitle 'Performance, decisions and priorities'
    PowerPointSlide -Title 'Performance trend' {
        PowerPointChart -InputObject $trend -Category Quarter -Value Revenue -Type Column -Title 'Revenue (USD m)'
        PowerPointChart -InputObject $trend -Category Quarter -Value Margin -Type Line -Title 'Margin (%)'
        Set-OfficePowerPointNotes 'Explain the margin before revenue.'
    }
    PowerPointSlide -Title 'Next-quarter priorities' { PowerPointTable -InputObject $priorities }
}

# Open, edit, save and keep the report
$doc = Open-OfficeWord -Path .\Status.docx
Update-OfficeWordText -Document $doc -Pattern 'Northwind' -Replacement 'Contoso' -SimpleMatch
Save-OfficeWord -Document $doc -Path .\Contoso.docx -ReportVariable saveReport
Close-OfficeWord -Document $doc
```

### C\#

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

// Small
OfficeConverter.Convert("Status.docx", "Status.pdf");

// A themed workbook
using var book = ExcelDocument.Create("Orders.xlsx", new() { Theme = OfficeTheme.Modern });
book.AddSheet("Orders").AddTable(orders);   // styled, frozen header, fitted columns
book.Save();

// A report, saved twice
using var doc = WordDocument.Create("Status.docx");
doc.AddHeading("Northwind migration", level: 1);
doc.AddTable(milestones);
WordChart chart = doc.AddChart(OfficeChartType.Line,
    OfficeChartData.From(trend, nameof(Trend.Week), nameof(Trend.Complete)),
    new OfficeChartOptions { Title = "Completion by week", AltText = "Completed milestones per week" });
doc.Save();
OfficeConversionReport pdf = doc.SaveAsPdf("Status.pdf");
```

## Optional console experience

PSWriteOffice ships its own format views and depends on no other module. Richer console output through [ConsoleMonster](https://github.com/EvotecIT/ConsoleMonster) (document outlines as trees, reports as panels, live progress for large batches) is detected at run time and opt-in, so the module never requires it.
