# OfficeIMO.Core guide

This guide covers the shared `OfficeIMO.Core` API beyond the [package README](../Sources/OfficeIMO.Core/README.md), which shows installation. Raster pipelines have their own page, [managed raster workflows](officeimo.core-raster-workflows.md).

## Lengths, colors and themes


`OfficeLength` stores whole EMUs and makes units explicit. Parsing and formatting
use invariant culture; a bare number means points. Fractional EMUs round to the
nearest whole EMU, with midpoint ties away from zero. Arithmetic throws on
overflow. `ToString()` displays points with up to four decimals and no trailing
zeros. Unit formats (`pt`, `cm`, `mm`, `in`, `px`) use the same display precision;
`emu` preserves the exact whole-EMU value for parsing back without loss.
`ToTwips()` and `ToHalfPoints()` perform coarser rounding when writing a
format; they do not change the stored length.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

OfficeLength width = OfficeLength.Parse("2.5cm");
OfficeLength padding = OfficeLength.Points(6);
OfficeLength total = width + padding * 2;
string display = total.ToString();            // "82.8661pt"
string exact = total.ToString("emu");         // "1052400emu", exact round trip
string centimeters = total.ToString("cm");    // "2.9233cm"

OfficeTheme theme = OfficeTheme.Modern.WithPalette(
    OfficeTheme.Modern.Palette.With(accent1: OfficeColor.Parse("#3458A4")));
OfficeColor accent = OfficeColor.Parse("Accent1");
OfficeColor rgb = accent.Resolve(theme);
```

`OfficeColor` keeps literal RGBA colors and semantic roles in the same value type.
`Accent1` through `Accent6`, `Text`, `TextMuted` and `Background` expose native theme
slot identities through `ThemeSlot`. `Success`, `Warning` and `Danger` have no
native slot and resolve to literal palette colors. Keep a role intact when writing
native theme references; call `Resolve(theme)` before reading RGBA channels or
formatting a literal hexadecimal/CSS color. `ToString()` preserves a role name.
Palette entries must be literal, preventing circular role references.

`OfficeColor.FromNormalizedRgb(r, g, b, alpha: 255)` retains finite RGB values in
the inclusive 0..1 range. `ToNormalizedRgb()` returns those values as a named
`(double R, double G, double B)` tuple; resolve theme roles before calling it.
The byte constructor, `FromRgb`, `FromRgba` and the `R`, `G`, `B`, `A` getters
keep their 0..255 units. Normalized literals project RGB to the nearest byte,
with midpoint ties to even, when byte channels are requested.

```csharp
OfficeColor precise = OfficeColor.FromNormalizedRgb(0.125, 0.5, 0.9, alpha: 17);
var channels = precise.ToNormalizedRgb();     // (0.125, 0.5, 0.9)
byte red = precise.R;                        // 32, the byte projection
string css = precise.ToCssColor();           // "#2080e611", also a byte projection
```

`ToHex`, `ToRgbHex`, `ToArgbHex`, `ToCssColor` and literal `ToString()` output
describe the byte projection. Parsing that output does not recover normalized
precision. Existing hexadecimal/CSS parsing, color transforms and byte-based
rendering keep their byte behavior; use `ToNormalizedRgb()` at boundaries that
need the retained values. Equality and hashing include precise RGB values and
byte alpha. An exact `byte / 255D` RGB triple equals its byte-constructed
counterpart and has the same hash; different precise values can share a byte
projection without being equal.

`OfficeTheme.Default` is `Modern`. `Classic`, `Minimal`, `Boardroom` and `Dark` are
also available. A theme contains `Palette`, `Fonts`, `TypeScale`, `TableStyle`,
`ChartStyle` and `Spacing`. Top-level `WithPalette`, `WithFonts`, `WithTypeScale`,
`WithTableStyle`, `WithChartStyle` and `WithSpacing` methods return customized
copies. Each component has a `With(...)` method with optional named replacements.
All components are immutable, and fallback-font and series-color lists are copied.
Core describes the identity; document packages apply it to their own formats.

`OfficeChartType` includes the existing flat renderer families and native 3-D,
stock, surface and modern chart families. `Column` and `Bar` mean clustered
columns and bars. `OfficeAlignment` describes shared horizontal alignment,
including direction-dependent `Start` and `End`. `OfficeImageFormat` and
`OfficePageOrientation` retain their existing Core definitions. A format's
supported subset remains part of that format's contract.

`OfficeChartOptions` carries a chart's title, width and height across Word, Excel
and PowerPoint. Pass it after the chart type and data, or after the category
selector in a typed chart call. `WordChartOptions` adds rounded corners,
`ExcelChartOptions` adds the worksheet row and column, and
`PowerPointChartOptions` adds slide placement and accessibility. Omitting options
keeps each format's native drawing defaults.

## Serializer mapping attributes


`YamlSerializer` (`OfficeIMO.Yaml`) and `TomlSerializer` (`OfficeIMO.Toml`) read one set of mapping attributes, so a model type maps to both formats the same way: `[OfficePropertyName]`, `[OfficeIgnore]` with `OfficeIgnoreCondition`, `[OfficeRequired]`, `[OfficeConstructor]`, `[OfficeDerivedType]` and `[OfficePolymorphic]`. `OfficeNamingPolicy` (`CamelCase`, `SnakeCaseLower`, `KebabCaseLower`) converts property names for both serializers' options.

## JSON data and JSON Schema


The JSON data model, JSON Schema validation, patches, pointers and JSONPath queries are in their own package,
[OfficeIMO.Json](../Sources/OfficeIMO.Json/README.md), which does not need `OfficeIMO.Core`.

## Conversion diagnostics


`OfficeConversionReport` records a completed conversion's `Source`, `Target`,
optional `OutputPath`, `ItemsWritten`, `Elapsed` and immutable `Diagnostics`.
Unreadable input, invalid arguments and I/O failures throw from converters.
`HasLoss` includes approximation, omission and unassessed fidelity; call
`ThrowIfLoss()` when the application requires conversion without reported loss.
The resulting `OfficeConversionException` carries the report.

`OfficeConversionResult<T>` carries a converted `Value` together with its
`OfficeConversionReport` for asynchronous conversions. `HasLoss` reads the
report's loss state, and deconstruction exposes both values:

```csharp
var report = new OfficeConversionReport("Word", "Text");
var result = new OfficeConversionResult<string>("Converted text", report);
var (text, conversionReport) = result;
conversionReport.ThrowIfLoss();
```

Each `OfficeDiagnostic` has a stable `Code`, `Severity`, `Message`, optional
`Location` and `Format`, and a separate `LossKind`. Severity alone does not establish
loss: a warning may require review without losing content, and an informational
finding may describe content that was not preserved. `OfficeDiagnosticCodes` is
the shared code catalog. For example, `OfficeDiagnosticCodes.ChartFlattened` is
`chart-flattened` across formats.

## Compare sequences and text


`OfficeDiff` (namespace `OfficeIMO.Diff`) computes edit scripts between any two sequences with an equality comparer, or between texts split into lines, words or user-perceived characters. The default Myers algorithm runs in linear space and returns a minimal script; `Patience` and `Histogram` align on unique or rare items first, which often reads better for moved blocks. `MaxWorkUnits` and `Timeout` bound the work: when a limit is reached the rest is reported as deleted and inserted, `LimitReached` is set, and the script still turns the old sequence into the new one.

```csharp
OfficeDiffResult<OfficeDiffToken> words = OfficeDiff.CompareWords(
    "The quick brown fox", "The slow red fox",
    new OfficeDiffOptions { SemanticCleanup = true });
IReadOnlyList<OfficeDiffToken> rebuilt = words.Apply(words.Old); // the new tokens

string patch = OfficeUnifiedDiff.Create(oldText, newText, "a/notes.txt", "b/notes.txt");
OfficeChangeSet changes = OfficeChangeSet.FromTextDiff(words);
string json = changes.ToJson();
string html = OfficeDiffHtmlReport.SideBySide(oldText, newText,
    new OfficeDiffHtmlOptions { Title = "Notes", Changes = changes });
```

`SemanticCleanup` folds short unchanged fragments between changes into one replacement. Text diffs also move each pure insertion or deletion to the equivalent position that starts and ends at whitespace, so whole words and sentences are reported. `OfficeChangeSet` is the format-neutral change list (inserted, deleted, replaced and moved changes with token, page and region anchors) that document comparers such as `PdfTextRedline` return.

## Bounded embedded payload reads


Native document owners create `OfficeEmbeddedPayloadInspection` sessions through
`InspectEmbeddedPayloads(options, cancellationToken)`. Core owns their common
descriptor and cumulative read contract; the format owner discovers and opens its
own payloads. No consumer needs to reopen private package parts.

```csharp
using OfficeIMO;

using OfficeEmbeddedPayloadInspection payloads = document.InspectEmbeddedPayloads(
    new OfficeEmbeddedPayloadInspectionOptions {
        MaxPayloads = 128,
        MaxPayloadBytes = 16L * 1024 * 1024,
        MaxTotalPayloadBytes = 64L * 1024 * 1024,
        MaxReadBytes = 64L * 1024 * 1024
    });
foreach (OfficeEmbeddedPayloadInfo payload in payloads.Payloads) {
    Console.WriteLine($"{payload.Id}: {payload.ContentType}");
    if (payload.SuggestedFileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) {
        using Stream bytes = payloads.OpenRead(payload.Ordinal);
        // Pass the selected document to the application's bounded consumer.
    }
}
```

Hashing is off by default. An inventory can report `Length = -1` and
`HasKnownLength = false` when the native owner cannot obtain the decoded size
without reading the payload. Unknown sizes are admitted during a selected read;
they never bypass the member or aggregate limits. `IncludeSha256 = true` requests
a bounded scan, and that scan shares `MaxReadBytes` with subsequent and repeated
reads. Distinct owner relationships remain distinct descriptors.

Keep the native document open while requesting new reads. Each returned stream
is a complete read-only detached copy; the caller disposes it, and it remains
usable after either the document or inspection session is disposed. Disposing a
session rejects new reads and releases its source callbacks. Limit failures retain
the `embedded-payload` owner, limit name and maximum in
`OfficeLimitExceededException`. External references are never fetched
and payloads are never executed. Native source, parser and expansion limits apply
separately; these byte ceilings do not measure all managed model allocations.

The assembly was previously named `OfficeIMO.Drawing`. Drawing became the original shared foundation because keeping these primitives together avoided a separate Core → Drawing → format dependency chain. As lifecycle, security, package, and data contracts accumulated, the package name stopped describing its actual responsibility. That same single zero-dependency foundation is now named `OfficeIMO.Core`; it was not split into another runtime dependency. Actual drawing APIs remain in `OfficeIMO.Drawing`, neutral data and flattening contracts use `OfficeIMO.Data`, security APIs remain in `OfficeIMO.Security`, and cross-document lifecycle, compatibility, capability, and conversion-report contracts use the root `OfficeIMO` namespace.

The managed VP8 decoder is maintained in `OfficeIMO.Core` under OfficeIMO's MIT license. It was ported from the same author's CodeGlyphX implementation. The lossy VP8 encoder is adapted from CodeGlyphX under Apache-2.0 and retains its source notices. Both implementations run inside Core without a CodeGlyphX runtime dependency. The [third-party notices](../Sources/OfficeIMO.Core/THIRD-PARTY-NOTICES.md) identify the incorporated code and its license files.

For bounded image sequences, format discovery, resize planning, shared text options, metadata-aware encoding, comparison, and visual fingerprints, see [managed raster workflows](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.core-raster-workflows.md). The examples use owned image types and document buffer and stream ownership, orientation, cancellation, and metadata omissions.

## Portable report drawings


`OfficeDrawingPortableExporter` exports a bounded `OfficeDrawing` as version 1 JSON for the JavaScript PDF drawing block. It preserves ordered solid-color paths, positioned Latin text, rectangular clips and positive uniform scaling. The producer and JavaScript consumer must load the same licensed static TrueType faces. Register those faces in `drawing.Fonts` and select their exact family:

```csharp
using OfficeIMO.Drawing;

var options = new OfficeDrawingPortableOptions("Report Sans");
if (!OfficeDrawingPortableExporter.TryExportJson(drawing, options, out string? json, out var diagnostics)) {
    throw new NotSupportedException(string.Join("; ", diagnostics.Select(item => item.Message)));
}
File.WriteAllText("chart.json", json!);
```

The exporter rejects unsupported elements before returning a payload. Gradients, transparency, post-composition color transforms, images, nonrectangular clips, rotated or wrapped text, variable/color fonts and complex text shaping are outside this profile. Solid strokes retain caps and joins; miter joins require a miter limit of ten. Pair positioning uses the existing Core font metrics; adjusted Latin runs become individually positioned characters. Fonts are supplied separately. Resource options bound elements, commands, nesting, text and JSON size. Drawing dimensions cannot exceed 14,400 points; coordinates must be finite and within one million points.

## Native VBA projects


`OfficeVbaProject` in the `OfficeIMO` namespace reads and writes the MS-OVBA
compound project used by Office documents. It uses the existing managed compound
storage and signature-binding infrastructure. Source editing requires no Python,
Office installation, COM automation, or additional runtime package.

```csharp
using OfficeIMO;

var project = OfficeVbaProject.Create("Automation");
project.AddModule("Helpers",
    "Public Function Value() As Long\r\nValue = 42\r\nEnd Function\r\n");
project.AddModule("Counter", "Public Count As Long\r\n", OfficeVbaModuleKind.Class);
OfficeVbaReference office = project.AddRegisteredReference("Office",
    new Guid("2DF8D04C-5BFA-101B-BDE5-00AA0044DE52"), 2, 8);
Console.WriteLine(office.Name);
File.WriteAllBytes("vbaProject.bin", project.Write().ToBytes());

var loaded = OfficeVbaProject.Load(File.ReadAllBytes("vbaProject.bin"));
loaded.ExportSources("automation-source"); // Destination must be new.
// Edit the numbered .bas/.cls files; vba-project.xml retains logical identities.
loaded.ImportSources("automation-source");
loaded.RenameModule("Helpers", "Tools");
File.WriteAllBytes("edited-project.bin", loaded.Write().ToBytes());
```

`Modules` exposes logical names, persistence kinds, and source including persisted
`Attribute` lines. `SetModuleSource`, `AddModule`, `RenameModule`, `DeleteModule`,
`AddRegisteredReference`, and `RemoveReference` operate on a detached model.
Module and reference lookup is case-insensitive. Renaming and reference removal
do not rewrite statements that use the old names or types; callers update those
statements explicitly. Adding a reference writes its identity without installing
or resolving a type library.

| Operation | Contract |
| --- | --- |
| Read | Bounded directory, reference, standard/class, document, and designer-source decoding. Unsupported directory records fail explicitly. |
| Create | Template-free project, standard modules, ordinary classes, and explicit registered references. Document adapters own host identities. |
| Edit | Replace source; rename/delete standard and ordinary class modules. Document/designer source retains its existing identity and opaque design. |
| Preserve | An unchanged write returns the exact original bytes. Edits retain unrelated streams, storage metadata, reference records, and untouched token-compressed module stream bytes. Existing raw source chunks are normalized without changing the source or its stream prefix. |
| Import/export | UTF-8 `.bas`/`.cls` source with an XML manifest. Import validates the entire batch before changing the model; omitted modules remain present. |
| Protection | Protected projects are readable and support unchanged writes. Mutation is rejected; protection is never bypassed or removed. |
| Signatures | The containing document adapter rejects a changed signed project unless `RemoveSignatures` is explicit. Re-sign after editing, before signing the whole package. |

Modules with source changes are rewritten without compiled prefixes. Writes clear
project compilation state and `__SRP_` caches so Office rebuilds them. Source uses
CRLF and the project's code page with strict character checks. Windows-1250 and
Windows-1252 are built in; other code pages must be available in the application's runtime or its
already registered encoding provider. The writer uses token-compressed chunks
and adapts their length for incompressible source, preserving the source bytes
without inserting padding. Reading existing raw chunks and unchanged-byte
preservation remain supported.

Input/output compound bytes and aggregate expanded directory/source each default
to 64 MiB. Configure `OfficeVbaReadOptions` and `OfficeVbaEditOptions` for a
different bounded workload. New module identifiers are ASCII VBA identifiers up
to 31 characters; existing Unicode module identities remain readable.

Document adapters retain a bounded recovery snapshot of the existing VBA payload
and child parts while applying an update. `OfficeVbaEditOptions.MaxRecoveryBytes`
controls that separate limit, which defaults to 64 MiB; `MaxProjectBytes`
continues to bound the new output, so a smaller replacement can replace a larger
existing project. Media data-part references in that VBA subgraph are rejected
before mutation. Recoverable storage failures restore the prior payload and
child parts, including Word's final named-module removal. If the backing storage
also prevents restoration or cleanup, the adapter throws
an `AggregateException` containing both failures; discard that document instance.

Word, Excel, and PowerPoint expose `GetVbaProject()` and
`SetVbaProject(OfficeVbaProject, ...)` over this same model. See their package
READMEs for document usage. This API edits source and preserves existing form
designers; it does not compile or execute VBA, create form designers, or provide
an Access database carrier.

## Mathematical drawing


`OfficeMathRenderer` renders the owned equation model using caller-supplied fonts.
Register a mathematical face in `OfficeMathRenderOptions.Fonts` and select its family
through `Font`. OpenType MATH constants, glyph variants and assemblies determine
fraction rules, script spacing, stretched delimiters, radicals and accents when
available. Fonts without those tables use the existing geometric fallback.

`PreferFontMathMetrics` selects font-derived layout, including available stretched
glyph variants and assemblies. Disable it explicitly when the application requires
the geometric fallback. Rendering cancellation applies during
font measurement and equation construction. These options do not execute scripts or
require an external rendering engine.

## Per-column row mapping


Automatic `reader.RowsAs<T>()` also supports positional records. Column names and
aliases bind to public properties, then their matching constructor parameters.
Getter-only record properties and record structs use the same constructor plan.
An explicit public parameterless constructor retains its existing path. Plain
value models without public constructors use default construction and assignments.
Constructor-bound models require every mandatory constructor column.
Optional parameters use their declared defaults. Constructor validation runs once;
its assigned values are retained. Ambiguous constructors require a caller factory.
Culture, custom conversion and redacted mapping errors apply to constructor values
as they do to mutable properties. Async and ordered parallel reads use the same plan.

`RowMapper<T>` in `OfficeIMO.Data` provides explicit assignments for any
`DbDataReader`. CSV and Excel use this shared mapper. `FromColumns` tries aliases
in the supplied order; required missing columns and ambiguous duplicate matches
fail before row projection.

```csharp
using OfficeIMO.Data;
using System.Data.Common;
using System.Globalization;

static IEnumerable<Invoice> ReadInvoices(DbDataReader reader) =>
    reader.RowsAs<Invoice>(map => map
        .FromColumns<int>(new[] { "Id", "InvoiceId" },
            (row, value) => { row.Id = value; return row; })
        .FromColumn<decimal>("Amount",
            (row, value) => { row.Amount = value; return row; },
            new RowMappingColumnOptions { Culture = CultureInfo.GetCultureInfo("fr-FR") })
        .FromColumn<DateTime>("Date",
            (row, value) => { row.Date = value; return row; },
            new RowMappingColumnOptions { DateTimeFormats = new[] { "yyyyMMdd" } })
        .FromColumn<string>("Note",
            (row, value) => { row.Note = value; return row; },
            new RowMappingColumnOptions { Optional = true }));

public sealed class Invoice {
    public int Id { get; set; }
    public decimal Amount { get; set; }
    public DateTime Date { get; set; }
    public string? Note { get; set; } = "No note";
}
```

Optional means the source column may be absent. Its assignment is skipped,
preserving the model's initialized value. Present empty or invalid values still
follow the normal conversion and nullability rules. Even when every configured
column is optional and absent, each source row produces a model.

The mapper snapshots each binding's culture and date-format list when it is
configured. Per-column date/time formats replace the reader's format list. Text
that matches none of them is a conversion error, unless the column sets
`AllowOtherDateTimeFormats`. A per-column `TypeConverter`
replaces the reader's converter for that binding. Returning `(false, null)`
selects built-in conversion; handled results, including null, take precedence.
The converter receives the value exposed by the reader before built-in
conversion. Excel numeric mappings retain the original date serial when a
converter declines.

The same controls apply to `RowsAs`, `RowsAsAsync` and `RowsAsParallel`.
Parallel converters must support concurrent calls. Source-value redaction
continues to follow the reader's mapping-error policy.

### Report every bad cell

Mapping stops at the first cell that cannot be converted and throws
`DataMappingException`. Set `MappingErrors` on `CsvLoadOptions` or
`ExcelReaderOptions` to read on and collect all of them:

```csharp
var errors = new DataMappingErrorCollection();
using var reader = CsvDocument.OpenReader("invoices.csv", new CsvLoadOptions {
    DateTimeFormats = new[] { "yyyy-MM-dd" },
    MappingErrors = errors
});

foreach (Invoice invoice in reader.RowsAs<Invoice>()) {
    Save(invoice);
}
foreach (DataMappingError error in errors) {
    Console.WriteLine($"Row {error.RowNumber}, {error.ColumnName}: {error.Message}");
}
```

- A row with a bad cell is left out, and each of its bad cells is reported. All
  other rows are returned.
- `RowNumber` counts data rows from 1. The header row is not counted; blank rows
  that the mapping skips are.
- Errors arrive while the rows are read, so the list is complete after the last
  row. It keeps the first 1,000 errors, or the number given to its constructor;
  `TotalCount` counts them all. Values and messages keep their first 1,024 characters.
- `Value` holds the stored value or text. It is null when mapping errors are
  redacted.
- A row that the model's constructor refuses is one error without a column name.
  A missing required column, and an exception from your own assignment or
  factory, still stops the read.
- Rows are mapped one after another while errors are collected, also by
  `RowsAsParallel` and with CSV `ParallelProcessing`.

## UTF-8 field text


On .NET 8 and later, `OfficeIMO.Data` provides UTF-8 text access for any
`IDataRecord`. `TryGetUtf8Text` discovers the optional `IDataReaderUtf8TextSource`
capability and borrows text from provider-owned UTF-8 storage. A provider may
initialize or update a text cache when a field is requested, including encoding
decoded strings and allocating UTF-8 storage. Consume the returned span before
advancing or closing the reader, or copy it when the bytes must survive those
operations. A provider can decline individual fields; the ordinary getters
remain available. A `false` result does not identify a null, and an empty text
field can return `true` with an empty span.

`GetUtf8Bytes` copies text into a buffer that the caller owns. It uses borrowed
bytes when available and otherwise encodes the provider's `GetString` result
with standard UTF-8 replacement handling and bounded temporary storage. String
conversion, null handling and cursor validation follow that provider's contract.
The existing `IDataRecord.GetBytes` method retains its provider's binary contract.

```csharp
using OfficeIMO.Data;
using System.Data;
using System.IO;

static void WriteFieldText(IDataRecord row, int ordinal, Stream destination) {
    byte[] buffer = new byte[4096];
    long offset = 0;
    while (true) {
        int copied = (int)row.GetUtf8Bytes(ordinal, offset, buffer, 0, buffer.Length);
        if (copied == 0) break;
        destination.Write(buffer, 0, copied);
        offset += copied;
    }
}
```

Offsets and lengths refer to bytes, so a copied segment can split a multi-byte
character. Passing a null buffer returns the total encoded byte length. An offset
at or beyond the end returns zero; negative offsets and lengths, and destination
segments outside the supplied buffer, are rejected.

### Factory mapping for borrowed models

On .NET 10, `RowsAsBorrowed<T>` projects unread rows through a caller factory,
including models declared as `ref struct`. Resolve column ordinals once and
construct the model with the provider's ordinary getters and borrowed-text API:

```csharp
using OfficeIMO.Data;
using System;
using System.Data.Common;
using System.Threading;

static long SumBorrowedInvoices(DbDataReader reader, CancellationToken cancellationToken) {
    int name = reader.GetOrdinal("Name"), id = reader.GetOrdinal("Id");
    long total = 0;
    foreach (BorrowedInvoice invoice in reader.RowsAsBorrowed<BorrowedInvoice>(row => {
        if (!row.TryGetUtf8Text(name, out ReadOnlySpan<byte> text))
            throw new InvalidOperationException("The name field does not offer borrowed UTF-8 text.");
        return new BorrowedInvoice(text, row.GetInt32(id));
    }, cancellationToken)) {
        total += invoice.Id + invoice.Name.Length;
    }
    return total;
}

public readonly ref struct BorrowedInvoice {
    public BorrowedInvoice(ReadOnlySpan<byte> name, int id) { Name = name; Id = id; }
    public ReadOnlySpan<byte> Name { get; }
    public int Id { get; }
}
```

The factory runs once per successful advance; repeated `Current` access returns
the cached model. Borrowed fields remain valid only until the reader advances,
changes results, closes, or is disposed. Consume them within the loop or copy
the fields that need to survive it. The caller retains ownership of the reader
after completion, early exit, cancellation, or factory failure. Cancellation is
observed between rows and before factory invocation; a running synchronous read
or factory cannot be interrupted. Getter and factory exceptions propagate
unchanged, and schema conversion follows the getters used by the factory.

This synchronous pattern enumeration has no asynchronous, parallel, or
materialization contract. Automatic ref-struct property or constructor mapping
is unsupported; ordinary models continue to use `RowsAs<T>` and `RowMapper<T>`.

## Image export density


`OfficeImageExportOptions.Quality(...)` selects shared density presets: `Preview` is 96 DPI, `Screen` is 192 DPI, and `Print` is 300 DPI. The presets set `Scale` and retain the selected fonts, layout, format, and safety limits. `Scale = 1` is 96 DPI in every format, so `Scale = 300D / 96D` renders at 300 DPI.

`OfficeDrawing.ToImage(options)` exports a detached drawing through the same raster limits, density metadata, codecs, deadline, and diagnostic policy. Raster output is rendered at the requested density. SVG retains vector geometry and text; it cannot add detail to embedded raster images. Register regular and bold font faces for consistent measurement and output across machines.

Interactive `OfficeDrawing` links accept HTTP(S), mail, telephone, and local relative or fragment targets. SVG import keeps the painted content but omits links with executable, data, file, or other unsupported schemes; direct `AddLink` calls reject those targets. SVG export retains accepted links as interactive anchors.

Raster strokes preserve fractional widths, caps, joins, miter limits, and dash phase. The renderer paints
overlapping pieces of one stroke together, so an extra point or intersecting subpath does not darken
translucent ink. Affine transforms apply to the stroke outline. Curve detail follows output density,
with a target error of 0.05 device pixels and a bounded segment count. Thin contour details contribute
their area even when they fall between sample rows. Image reduction averages premultiplied colors
before bilinear placement; explicit nearest-neighbor drawing retains its pixel-art behavior.

`OfficeFontInfo.Face` carries numeric weight, stretch, and slant through measurement, raster painting,
and SVG export. Register the faces a document needs and request the descriptor directly:

```csharp
var drawing = new OfficeDrawing(240, 80);
drawing.Fonts.Add("Inter", File.ReadAllBytes("Inter-Regular.ttf"), new OfficeFontFaceDescriptor(400));
drawing.Fonts.Add("Inter", File.ReadAllBytes("Inter-Medium.ttf"), new OfficeFontFaceDescriptor(500));
drawing.AddText("Monthly report", 12, 12, 216, 56,
    new OfficeFontInfo("Inter", 20, new OfficeFontFaceDescriptor(500)));
```

Face matching follows CSS ordering within the requested family. Missing faces use the available
matching face and existing fallback policy. Simulated bold paints its combined outline once,
preserving the requested opacity.

Raster font selection checks glyph coverage before using its default font. When no selected font
can paint the text, the managed stroke fallback keeps basic text and common list markers visible:
`•`, `◆`, `■`, `□`, `❖`, `➢` and `✔`. Other unsupported characters use a placeholder. Register a font
with the required glyphs when the document needs broader script coverage or exact typography.

## Prepare scanned images


`OfficeScanProcessor` in `OfficeIMO.Drawing` prepares a separately owned raster for OCR. It supports explicit quarter-turns, manual straightening, confidence-filtered deskew, local paper-brightness normalization, black and white levels, gamma, grayscale or bilevel output, and proportional downsampling:

```csharp
using OfficeIMO.Drawing;

OfficeScanProcessingResult processed = OfficeScanProcessor.Process(sourceImage,
    new OfficeScanProcessingOptions {
        Deskew = true,
        NormalizeBackground = true,
        ColorMode = OfficeScanColorMode.Grayscale,
        MaxDimension = 3000
    }, cancellationToken);
OfficePoint sourcePoint = processed.Report.ProcessedToSource.TransformPoint(ocrPixelPoint);
```

The source image stays unchanged. The report records transformations, skipped decisions, estimated managed buffers, and a blank-page suggestion; pages are never removed. Pixel, buffer, and analysis-work limits throw `OfficeLimitExceededException`, allowing the caller to retain the original. The operation does not detect quarter-turn orientation itself; an OCR provider or the caller supplies that evidence.

PNG optimal encoding preserves exact scan samples using grayscale, gray-alpha, RGB, RGBA, or palette layouts, including one-bit black/white output. It does not threshold or quantize the scan. Byte, stream, and buffer-writer APIs share the selection; read IHDR when inspecting samples. The raster-encoding section below describes color metadata and compression settings.

`OfficeScanProcessor.CorrectPerspective(image, options)` creates a rectangular raster from four normalized source corners. `OfficeScanPerspectiveOptions` requires a convex, clockwise quadrilateral inside the source image. The result includes a projective mapping in both directions so consumers can place recognized text back on the original. Perspective correction is separate from the affine transform reported by ordinary scan cleanup. Curved-page dewarping remains unsupported.

## Shared contracts and primitives


### Write any file safely

`OfficeFile` writes state, settings and exports the way OfficeIMO saves documents. The content goes to a temporary file in the same folder, which takes the destination's place once it is complete. A reader gets the old content or the new, and a failed or canceled write leaves the old file as it was.

```csharp
using OfficeIMO;

OfficeFile.WriteAllText("state.json", json);

OfficeFile.Write("report.csv", stream => {
    using var writer = new StreamWriter(stream);
    writer.WriteLine("Name,Total");
});

try {
    await OfficeFile.WriteAllTextAsync("settings.json", json, new OfficeFileWriteOptions {
        LockTimeout = TimeSpan.FromSeconds(10),
        OwnerOnly = true
    }, cancellationToken);
} catch (OfficeFileInUseException error) {
    Console.WriteLine($"Close the program that uses {error.Path} and try again.");
}
```

Every call creates a missing folder and returns the full path it wrote. `OfficeFileWriteOptions` has four settings:

| Setting | Default | Effect |
| --- | --- | --- |
| `FileConflict` | `Replace` | Replaces an existing file, fails, or writes to the first free numbered name. |
| `LockTimeout` | 2 seconds | How long to wait for a program that has the destination open. `TimeSpan.Zero` doesn't wait; `Timeout.InfiniteTimeSpan` waits until the call is canceled. Only Windows blocks replacing an open file. |
| `FlushToDisk` | `true` | Waits until the content is on the disk before publishing it, so a power failure can't leave an empty file under the name. Turn it off for large batches that are easy to produce again. |
| `OwnerOnly` | `false` | Gives access only to the account that writes the file, plus SYSTEM and administrators on Windows, also when the replaced file was open to others. The write fails on a file system without permissions, such as FAT. |

Without `OwnerOnly`, a replaced file keeps its permissions, and a new file gets the folder's. On Windows a replaced file also keeps its creation time and attributes and, without `OwnerOnly`, its compression and extra data streams, such as the mark of a downloaded file. Such a file, or an encrypted one, needs several steps to replace, so for a moment another program may not find it.

`OfficeFile.WriteViaPath` does the same for a writer that takes a path, and `OfficeFile.Publish` puts a finished file in place.

### Read a file you don't trust

`OfficeFile.ReadAllBytes` and `ReadAllBytesAsync` read a file or a stream, but never keep more than the size you allow. The limit also holds for a file that grows while it is read, and for a stream that doesn't know its length, such as a network response.

```csharp
using OfficeIMO;

try {
    byte[] content = OfficeFile.ReadAllBytes("upload.json", maxBytes: 10 * 1024 * 1024);
} catch (OfficeLimitExceededException error) {
    Console.WriteLine($"The file is larger than {error.Limit} bytes.");
}
```

A stream is read from its current position and stays open.

When the path or name comes from a document, check it first:

```csharp
string path = Path.Combine(folder, nameFromDocument);
if (!OfficeFile.IsSameOrInside(path, folder)) {
    throw new InvalidDataException("The document names a file outside its folder.");
}

string safeName = OfficeFile.ToSafeFileName(titleFromDocument);
```

`IsSameOrInside` follows links, so a link in the folder that points somewhere else is outside. `ToSafeFileName` turns any text into a name that Windows, Linux and macOS accept.

### Document lifecycle policy

```csharp
using OfficeIMO;

var loadOptions = new OfficeLoadOptions {
    AccessMode = OfficeDocumentAccessMode.ReadOnly,
    PersistenceMode = OfficeDocumentPersistenceMode.Explicit
};
```

Word, Excel, and PowerPoint expose format-specific options derived from these shared contracts.

Canceling a save before its destination changes leaves the old file or stream content untouched. Once a stream that can seek has started to change, the save finishes, so it never holds a cut-off document. A stream that can't seek, such as a network response, stops where it is.

### Shared operation and conversion results

OfficeIMO format packages keep their typed diagnostics while sharing a small result contract from
`OfficeIMO.Core`:

```csharp
using OfficeIMO;

IOfficeResult operation = operationResult;
if (!operation.Succeeded) {
    // Inspect the concrete result for its typed failure details.
}

IOfficeResult<MyDocument> documentResult = operationResult;
MyDocument document = documentResult.RequireValue();

OfficeConversionResult<MyDocument> conversion = conversionResult;
conversion.ThrowIfLoss();
MyDocument losslessDocument = conversion.Value;
```

`IOfficeResult<T>` standardizes `Succeeded`, `Value`, and `RequireValue()`.
`OfficeConversionResult<T>` carries a non-null `Value` with its `Report`, `HasLoss`, and
`ThrowIfLoss()`. Concrete results continue to expose format-specific diagnostics, warnings,
or exceptions; the shared interface does not reduce them to an untyped error string.

### Portable AES for restricted hosts

Browser WebAssembly and other hosts without synchronous platform AES can explicitly supply the dependency-free managed
AES-CBC provider to a format API that accepts `IOfficeAesCryptographyProvider`. Desktop and server applications should
normally keep using their native platform AES implementation.

```csharp
using OfficeIMO.Security;

IOfficeAesCryptographyProvider aes = OfficeManagedAesCryptographyProvider.Default;
```

### Colors and vector intent

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

OfficeColor accent = OfficeColor.Parse("#336699");
OfficeColor printBlue = OfficeColorSpaceConverter.FromCmyk(1, 0.45, 0, 0.15);
OfficeImageFit fit = OfficeImageFit.Contain;

var badge = OfficeShape.RoundedRectangle(120, 32, 8);
badge.FillColor = OfficeColor.WhiteSmoke;
badge.StrokeColor = accent;
badge.Shadow = new OfficeShadow(OfficeColor.Black, 0.18, 3, 4);
```

Use `OfficeIccColorProfile` when an application already has embedded ICC profile bytes and needs the
same bounded, dependency-free conversion used by OfficeIMO renderers:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

byte[] profileBytes = File.ReadAllBytes("display.icc");
if (OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile) &&
    profile.TryConvert(new[] { 0.25D, 0.5D, 0.75D }, out OfficeColor converted)) {
    Console.WriteLine(converted.ToHex());
}

if (profile?.HasOutputTransform == true &&
    profile.TryConvertToDevice(OfficeColor.CornflowerBlue, OfficeIccRenderingIntent.RelativeColorimetric, out double[] deviceColor) &&
    profile.TrySoftProof(OfficeColor.CornflowerBlue, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor proofed)) {
    Console.WriteLine($"Device channels: {string.Join(", ", deviceColor)}; proof: {proofed.ToHex()}");
}
```

The managed contract accepts bounded RGB and Gray matrix/TRC input-device and display-device profiles
plus RGB, CMYK, or three-to-eight-channel (`3CLR`–`8CLR`) LUT8 input transforms with a Lab profile
connection space and LUT16 input transforms with an XYZ or Lab profile connection space. For LUT and ICC v4 `mAB` profiles,
conversion selects `A2B1` for relative or absolute colorimetric intent and `A2B2` for saturation intent,
falling back to `A2B0` when the intent-specific transform is absent. It also accepts bounded ICC v4
RGB, CMYK, and `3CLR`–`8CLR` A2B `mAB` input transforms, plus RGB/CMYK B2A `mBA` output transforms using the
specification-defined curve, variable-grid CLUT, matrix, and offset combinations. Multichannel profiles support input conversion only. Output conversion is
available through a valid `B2A0` transform or
the synthesized inverse of a supported RGB matrix/TRC profile; optional intent-specific tags fall back
to `B2A0` when that transform is present. `TryCreate` returns `false` for unsupported
input profile classes and transform types, while malformed or unsupported optional output transforms
leave `HasOutputTransform` false so the caller can choose an explicit color-management provider or
fallback instead of receiving a silent approximation.

### Image metadata and complete-content validation

`OfficeImageReader` exposes `JpegComponentCount` and
`TiffPhotometricInterpretation` on `OfficeImageInfo` as nullable header evidence.
The JPEG value is the frame's declared component count. The TIFF value is the raw
PhotometricInterpretation tag from the first classic-TIFF or BigTIFF directory;
missing, malformed or duplicate tags produce null. TIFF value 2 declares RGB and
5 declares separated samples. Three JPEG components alone do not prove RGB.
Neither field establishes valid pixel data, an ICC profile or color-managed
rendering. Manually constructed metadata and other image formats leave these
fields null. Use the decoder and explicit profile APIs for their separate checks.

`OfficeRasterImage.Load` preserves encoded color channels and applies supported image orientation.
It does not normalize embedded ICC profiles, PNG gamma, or chromaticities. The profile of the file is in
`image.Metadata.IccProfile`, and saving keeps the colors:

- PNG, JPEG, WebP, TIFF and AVIF files get an RGB profile together with the unchanged pixels. EXIF, XMP and IPTC data is written only when you pass it in `OfficeRasterEncodingOptions.Metadata`.
- GIF, BMP, TGA, PBM and icon files get pixels converted to sRGB. So does every format when the picture has a gray profile, and AVIF for a picture of gray pixels only.
- A CMYK or damaged profile, and an RGB profile in a gray file, doesn't describe the loaded pixels and is left out.
- Own metadata in the options is written as it is, and only a profile in it is used. Set `image.Metadata = null` to save the stored values without a profile.

Processing methods keep the profile. Colors passed to drawing methods are sRGB, so an image with another profile is converted to sRGB
when you draw a color other than black or white, or an image with a different profile, onto it. AVIF and HEIC pictures with only color codes, HDR ones included, load as sRGB.
Documents, drawings and format conversions apply the embedded profile of a picture and report one they cannot apply.
A PNG without a profile whose gamma and chromaticities differ from sRGB gets a small profile with these values in `image.Metadata.IccProfile` when it is loaded.
CMYK pixels of a JPEG, TIFF, JPEG XR or JPEG 2000 file load as RGB through `OfficeColorSpaceConverter.FromCmyk`, which approximates a coated offset print. An embedded profile takes precedence in documents, drawings and conversions.

For already unpacked, tightly packed 8-bit RGB, CMYK, or supported multichannel device samples, use the explicit raster
converter with the corresponding embedded profile bytes:

```csharp
OfficeIccRasterConversionStatus status = OfficeIccRasterConverter.TryConvertToSrgb(
    deviceSamples, width, height, profileBytes,
    new OfficeIccRasterConversionOptions {
        MaxProfileBytes = 1024 * 1024,
        MaxPixels = 1_000_000
    },
    out OfficeRasterImage? srgbImage);
if (status != OfficeIccRasterConversionStatus.Converted) {
    throw new InvalidDataException($"ICC raster conversion rejected the input: {status}");
}
```

The converter uses the shared ICC matrix/TRC and LUT engine. It rejects malformed or unsupported
profiles and incomplete sample buffers, and accounts for the source, profile parser, and RGBA output
before allocating pixels. The default ceilings are 4 MiB of ICC data, 4 million pixels, and 256 MiB
of accounted managed memory; callers can lower them. The result is opaque sRGB pixels. Alpha,
planar samples, higher bit depths, and extraction of device channels from encoded images are separate
format concerns. The [independent color corpus](../Sources/OfficeIMO.Drawing.Tests/TestAssets/IccColorCorpus/SOURCE.md)
checks matrix RGB, ICC v4 LUT RGB, and CMYK LUT swatches against LittleCMS.

`OfficeImageOptimizer` keeps the ICC profile or, when its metadata policy or the output format drops it,
converts the pixels to sRGB. It adds `IMAGE_COLOR_PROFILE_NOT_APPLIED` when it cannot.

SVG import follows how browsers draw a file. That covers the filter primitives,
the CSS filter functions, pattern fills and strokes, `context-fill` and `context-stroke`, clip paths and masks,
symbols, nested and embedded SVG, HTML labels in `foreignObject`, and the first of several
elements that share an id. A file that breaks a rule is drawn as far as a browser draws it, for
example up to the first mistake in a path.

The unsupported count of `TryRead` covers what a browser would show and the drawing does not.
Editor metadata, unknown elements, animations, `:hover` rules, references to missing elements and
files that a browser never loads for a picture do not count. Word, Excel, PowerPoint and PDF use
the vector drawing only when the count is zero.

Simple blurs, offsets and drop shadows keep a vector approximation. Other filters are
drawn into a managed RGBA buffer that becomes a PNG in the scene. The buffer is finer than one
pixel per unit for small drawings and gets coarser when the work budget of the document is
short. One filter can have 128 primitives. Filtered text is part of that picture and stays in
the scene as logical `ActualText`, and links keep their area. Pass
a cancellation token to `OfficeSvgDrawingReader.TryRead` to cancel import and filter work.

SVG import loads embedded `@font-face` data through the bounded font loader into the drawing's scoped font collection. Font weight, stretch, slant and Unicode ranges participate in text fallback; an embedded font that cannot be used counts as unsupported, while remote and local font sources are skipped, as browsers do for pictures. CSS `image-rendering` retains nearest-neighbor sampling when a drawing is exported and reopened.

Clip paths can combine shapes, text and references, with their own transforms, even-odd filling
and either coordinate system.
Imported SVG text retains its full glyph paint inside an explicit root viewport
clip. Text measurements determine layout, while the viewport and authored clip
paths determine visible paint. Scene inspection should traverse drawing groups
and effect groups to reach their text and shape content.
Shape geometry crossing a nested SVG or symbol viewBox is retained until the viewport clip is applied.
Local symbols without a `viewBox` retain their user coordinates and inherit paint from
their `use` element. Symbol dimensions clip the content; they do not rescale it.
Native import resolves omitted dimensions from the containing viewport. Caller-raster
safety checks require explicit symbol width and height in documents with nested
viewports or symbol references whose viewport context cannot be resolved by that check.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

OfficeImageInfo info = OfficeImageReader.Identify("logo.png");
Console.WriteLine($"{info.Width}x{info.Height} {info.ContentType}");

// Use content verification when an extension must not identify invalid bytes.
byte[] bytes = File.ReadAllBytes("upload.svg");
bool verified = OfficeImageReader.TryIdentifyByContent(bytes, "upload.svg", out OfficeImageInfo upload);

OfficeImageFit fit = OfficeImageFit.Contain;
```

`TryIdentify(...)` retains the metadata reader's extension fallback. `TryIdentifyByContent(...)`
may use a file name to select the SVG parser, but succeeds only when the bytes match a supported format.

### Text shaping and vertical text

Font resolution, glyph coverage, shaping diagnostics, and baseline placement are shared by the
raster, SVG, and PDF drawing routes. Use `OfficeDrawing.AddVerticalText(...)` for top-to-bottom text.
The optional `OfficeIMO.Drawing.HarfBuzz` package supplies full OpenType shaping and true vertical
advances to raster outline rendering. SVG retains one searchable logical string and explicitly marks
browser-native shaping with vertical writing attributes. PDF uses positioned embedded glyphs when
the provider supplies complete vertical advances and logical coverage and the writer can align the
glyph ink within its text box. Otherwise it retains searchable stacked text, reports a typed
approximation, and strict conversion profiles reject that approximation.

Without vertical glyph positions of a provider, raster output lays the column out as browsers do for
the SVG: Latin letters and digits lie on their side and keep their own widths, and East Asian
characters stand upright and take one em each. Punctuation, brackets and small kana need forms that
only a provider selects, so text with them reports a shaping approximation.

SVG and raster output take line breaks, line heights and baselines from one layout in document units,
so text drawn with the same registered fonts stands in the same place in an SVG and in an image of
any `Scale`. Text without wrapping, padding or vertical alignment starts one font size above its first
baseline and breaks only at its own line breaks, also when it is rotated, mirrored or underlined.
A single line that is wider than its frame is shortened with an ellipsis in both, and the SVG keeps
the whole text in `aria-label`. Text with line breaks of its own stays whole, and so does text with
`OfficeTextOverflowBehavior.Clip`: add it inside a clipped drawing to hide what lies outside the frame.

EM QUAD (`U+2001`) and EM SPACE (`U+2003`) retain their font's mapped
advances. When these scalars are missing, `OfficeFontFaceCollection` tries eligible
registered fallback faces before synthesizing a blank advance of one em for
supported TrueType or CFF fonts. Automatic fallback selection respects declared
font ranges and complete-grapheme coverage.
Measurement and outline cursor placement use the same advance. This missing-space
fallback is limited to these two scalars.

Use `TryValidateContent(...)` at ingestion and export boundaries that must reject incomplete or
corrupt image bodies. It applies the shared encoded-payload limit, validates the complete known
container, decodes supported raster bodies, and validates every ICO entry. Both byte-array and
stream overloads return the validated metadata; seekable streams are restored to their original
position.

```csharp
using System.IO;
using OfficeIMO;
using OfficeIMO.Drawing;

byte[] upload = File.ReadAllBytes("upload.png");
bool validBytes = OfficeImageReader.TryValidateContent(upload, "upload.png", out OfficeImageInfo byteInfo);

using Stream input = File.OpenRead("upload.png");
bool validStream = OfficeImageReader.TryValidateContent(input, "upload.png", out OfficeImageInfo streamInfo);
```

### Bounded SVG safety checks

Use `IsWithinSafetyLimits(...)` before sending untrusted SVG to the ChartForgeX raster fallback. The predicate models the packaged ChartForgeX rasterizer's resource, reference, style, and work behavior; it is not a general safety approval for arbitrary SVG renderers:

```csharp
using OfficeIMO.Drawing;

byte[] svg = File.ReadAllBytes("upload.svg");
var limits = new OfficeSvgDrawingReaderOptions {
    MaxElements = 10_000,
    MaxViewportDimension = 8_192,
    MaxViewportPixels = 16 * 1024 * 1024
};

if (!OfficeSvgDrawingReader.IsWithinSafetyLimits(svg, limits)) {
    throw new InvalidDataException("The SVG exceeds the accepted safety profile.");
}
```

A `true` result means the payload is well-formed SVG and stays within the input, XML nesting, viewport, path-command, element, rendered-reference, rendered-payload, projected raster-paint, and filter-work ceilings enforced for the ChartForgeX fallback. It does not authorize network access or external resource loading by another renderer, and it does not mean every SVG feature can be projected into an `OfficeDrawing`. Apply renderer-specific resource and execution policies before using another SVG engine. `TryRead(...)` performs OfficeIMO's vector projection and reports unsupported features; use it when the drawing result is required.

`MaxElements`, `MaxViewportDimension`, and `MaxViewportPixels` can be lowered for an application policy or raised for trusted input up to their documented hard maxima. They do not relax the fixed 32 MiB input, nesting, path-command, transform, reference-depth, conservative stylesheet/reference, or 256-viewport raster-work checks. Raster work includes projected paint bounds and the estimated cost of blur, morphology, convolution, and turbulence filter parameters.
### Inspect and remove provenance carriers

`OfficeIMO.Provenance` inspects C2PA Content Credentials and IPTC Digital Source Type declarations without loading a cryptographic provider. The bounded parsers understand the format-native carriers used by JPEG, PNG, WebP, GIF, TIFF, SVG, AVIF, HEIC, MP4 (read only), ZIP-based document packages, and structured or variation-selector text.

```csharp
using OfficeIMO.Provenance;

OfficeProvenanceReport report = OfficeProvenanceInspector.InspectFile("generated-image.png");
Console.WriteLine($"C2PA: {report.HasC2paManifest}");
Console.WriteLine($"Generative AI declaration: {report.HasGenerativeAiDeclaration}");

OfficeProvenanceRemovalResult removal = OfficeProvenanceRemover.RemoveFile(
    "generated-image.png",
    "clean-image.png");

foreach (OfficeProvenanceChange change in removal.Changes) {
    Console.WriteLine($"{change.Carrier}: {change.Location}");
}
```

Removal is selective. It removes structurally valid C2PA carriers and AI-specific `trainedAlgorithmicMedia` or `compositeWithTrainedAlgorithmicMedia` declarations while preserving unrelated metadata and non-AI source declarations. The generic Core API blocks signed ZIP packages because rewriting the package invalidates its signatures; callers that own the complete document save must handle signature invalidation separately.

Each valid Content Credentials record also carries a summary of what its active manifest claims: the generator, the recorded actions with their software agent and digital source type, ingredients, and the signer and issuer names from the signing certificate.

```csharp
foreach (OfficeProvenanceEvidence evidence in report.Evidence) {
    if (evidence.Manifest is { } manifest) {
        Console.WriteLine($"{manifest.ClaimGenerator} · AI: {manifest.DeclaresGenerativeAi} · signed by {manifest.SignedBy}");
    }
}
```

The summary repeats the record's statements; it does not check them. Structural inspection does not claim that a manifest is authentic or trusted. Install `OfficeIMO.Security` and use `OfficeC2paVerifier` when content binding, signature mathematics, and certificate trust must be checked.

For an evidence-oriented result, combine structural carriers, optional cryptographic verification, exact Unicode findings, and vendor-specific detectors without collapsing them into an unreliable universal AI verdict:

```csharp
OfficeProvenanceAssessmentReport assessment =
    OfficeProvenanceAssessment.InspectFile("article.md");

Console.WriteLine($"Verified credential: {assessment.HasVerifiedContentCredential}");
foreach (OfficeProvenanceSignalResult signal in assessment.ProviderSignals) {
    Console.WriteLine($"{signal.ProviderName}: {signal.Status}");
}
```

`IOfficeProvenanceSignalDetector` is deliberately provider-specific. A detector reports its own durable-media watermark, statistical-text watermark, visible disclosure, or deterministic artifact and keeps `NotDetected`, `Inconclusive`, `ProviderUnavailable`, and `Error` distinct. OfficeIMO does not turn the absence of one vendor's signal into “human-authored.”

Detectors and verifiers receive the caller's `CancellationToken` as the last parameter of `Detect` and `Verify`; assessment and workflow calls pass their token through, so providers that perform long-running work can stop early.

Use `OfficeTextIntegrityReview.Inspect(text)` and read its `Report` to find exact invisible and context-sensitive Unicode code points. It reports offsets, code points, and risk; it does not call those characters an AI watermark. Format content-safety reports also mirror these as selectable `NonPrintingUnicode` findings when the owning adapter can verify and rewrite the exact native text node. Cleanup has no blanket mode: callers pass only reviewed finding IDs, so legitimate joiners, variation selectors, and typographic spaces are not silently normalized.

`OfficeProvenanceAssessmentReport.TextIntegrityStatus`, `VerificationStatus`, and `ProviderSignalsStatus` describe whether each check ran. A disabled or unsupported text check has no report; an absent provider is `NotConfigured`. Provider-specific result statuses retain their separate conclusions.

`OfficeTextIntegrityReview` binds occurrence selections to the exact source text and exports a separate copy without normalization:

```csharp
var review = OfficeTextIntegrityReview.Inspect("invoice\u202E123 · language joiner: a\u200Db");
// After reviewing occurrence 0 (the directional override), remove only that occurrence.
byte[] copy = review.ExportSelected(review.Text, new[] { 0 });
```

For files, pass the encoded bytes to `Inspect(bytes)`. Strict UTF-8 and BOM-declared UTF-16/32 are supported. Export retains the original encoding, BOM, line endings, and all unselected characters. `RemoveSelected(currentText, indices)` rejects changed source text and invalid indices; callers must inspect edits again. The review also exposes hashes of the decoded UTF-16 code units and, for file inputs, the original bytes.

### Inspect concealed content before model ingestion

`OfficeIMO.ContentSafety` is separate from provenance. It reports native hidden text, white-on-white or otherwise low-contrast text, tiny or zero-size text, off-canvas/clipped content, notes/comments/alternative text, and exact Unicode evidence through the format package that understands the file. Concealment can be legitimate accessibility, review, layout, or metadata content; it is not an AI watermark or an authorship verdict.

`OfficeContentInstructionDetector.Analyze(text)` also provides advisory instruction signals for text consumers.
It inspects at most one million source characters, 32 inline Base64 candidates and 32,768 decoded characters by
default. Base64 inspection supports one layer of printable UTF-8 text and line-wrapped tokens; it never executes
or returns decoded instructions. `IsComplete` reports budget coverage, not safety. `Detect(text)` returns the same
signal identifiers for callers that only need a bounded heuristic list. Source text remains unchanged.

```csharp
using OfficeIMO;
using OfficeIMO.ContentSafety;
using OfficeIMO.Word;

OfficeContentSafetyReport report = OfficeDocument.Inspect("candidate.docx",
    new OfficeInspectOptions { ContentSafety = new OfficeContentSafetyOptions() }).ContentSafety!;
foreach (OfficeContentSafetyFinding finding in report.Findings) {
    Console.WriteLine($"{finding.Risk}: {finding.Kind} at {finding.Location}");
}

OfficeContentSafetyFinding[] reviewed = report.Findings
    .Where(item => item.IsInstructionLike)
    .ToArray();

WordDocument.RemoveSelectedContent(
    "candidate.docx",
    "candidate.cleaned.docx",
    new OfficeContentCleanupSelection(reviewed.Select(item => item.Id)));
```

SVG uses the same report and selection contracts through the native drawing owner. The inspection resolves presentation attributes and the bounded stylesheet cascade, then uses the drawing renderer for clipping, compositing, paint-order, and background evidence. Visual comparison findings are report-only: a bounded native render cannot prove browser-equivalent shaping and paint. Exact cleanup remains available for supported source-local structural findings and reviewed Unicode code points. Text in reusable definitions, `use` or `tref` targets, conditional branches, unrecognized elements, and documents with scripts, event handlers, executable links, or animation also remains report-only because removing one source node can alter a different visible instance, renderer-selected branch, or runtime state.

```csharp
using OfficeIMO.ContentSafety;
using OfficeIMO.Drawing;

OfficeContentSafetyReport svgReport =
    OfficeSvgDrawingReader.InspectContentSafety("diagram.svg");

OfficeContentSafetyFinding[] concealedSvgText = svgReport.Findings
    .Where(item => item.CleanupCapability == OfficeContentCleanupCapability.RemoveText)
    .ToArray();

OfficeSvgDrawingReader.RemoveSelectedContent(
    "diagram.svg",
    "diagram.cleaned.svg",
    new OfficeContentCleanupSelection(concealedSvgText.Select(item => item.Id)));
```

Visual paint-order comparisons use explicit count and cumulative rendered-pixel budgets on `OfficeSvgDrawingReaderOptions`, plus fixed aggregate CSS-match and document-transformation ceilings. Callers can lower the public budgets for hostile-input services or set `MaxContentSafetyVisualComparisons` to zero for structural-only inspection; the resulting report records that visual evidence was disabled. The safety inspection fails closed when declarations, values, selectors, at-rules, cascade keywords, or CSS work exceed the supported bounded subset, rather than using partial style evidence for removable findings. A changed UTF-8 cleanup result must also remain within the native SVG reader's hard input limit so reopen validation cannot be bypassed by encoding expansion.

Cleanup is always selection-based and stale-evidence checked. The adapter reopens and reinspects the rewritten artifact; it does not provide a blanket “remove anything unusual” switch. See the [content safety support matrix](../Docs/officeimo.content-safety-support-matrix.md) for exact format coverage and renderer boundaries.

Transformations can make an existing Content Credential invalid. `OfficeProvenanceLifecycle.FinalizeFile` makes the disposition explicit:

```csharp
var disposition = new OfficeProvenanceTransformationOptions {
    Policy = OfficeProvenanceTransformationPolicy.PreserveIfUnchanged
};

OfficeProvenanceTransformationResult audit = OfficeProvenanceLifecycle.FinalizeFile(
    sourcePath: "source.png",
    candidatePath: "resized.png",
    outputPath: "final.png",
    options: disposition);
```

The default blocks a changed credentialed source. Applications must explicitly select `RemoveInvalidated` for auditable carrier removal or `SignAsDerived` with an `IOfficeProvenanceSigner`, such as `OfficeC2paSigner` from `OfficeIMO.Security`, which records the source as the parent ingredient. Package-owned Word, Excel, PowerPoint, Visio, OpenDocument, EPUB, and PDF removal adapters remain the correct surfaces when package signatures also need safe disposition.

The [provenance support matrix](../Docs/officeimo.provenance-support-matrix.md) records the exact carriers, strict-removal behavior, verification boundary, and known limits.

### Encode common raster formats

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var image = new OfficeRasterImage(320, 180, OfficeColor.White);
var options = new OfficeRasterEncodingOptions {
    Jpeg = new OfficeJpegEncodeOptions { Quality = 90 },
    Tiff = new OfficeTiffEncodeOptions {
        Compression = OfficeTiffCompression.Lzw,
        Predictor = OfficeTiffPredictor.Horizontal
    }
};

byte[] jpeg = image.ToBytes(OfficeImageExportFormat.Jpeg, options);
byte[] tiff = image.ToBytes(OfficeImageExportFormat.Tiff, options);
byte[] webp = image.ToBytes(OfficeImageExportFormat.Webp, options);
```

`Save` writes directly to a caller-owned stream when materializing another complete output array would be wasteful, or to a file whose extension selects the format:

```csharp
using (Stream output = File.Create("photo.webp")) {
    image.Save(output, OfficeImageExportFormat.Webp, options);
}

image.Save("photo.png", options);
```

The stream overload leaves the destination open. PNG and lossless WebP default to `OfficeImageEncodingEffort.Balanced`. Select effort on the existing format options; document conversion options expose the same settings through `RasterEncoding`:

```csharp
var exportOptions = new OfficeImageExportOptions();
exportOptions.RasterEncoding.Png.Effort = OfficeImageEncodingEffort.Smallest;
exportOptions.RasterEncoding.Webp.Effort = OfficeImageEncodingEffort.Smallest;

// The same settings work with direct raster encoding.
options.Png.Effort = OfficeImageEncodingEffort.Fast;
byte[] fastPng = image.ToBytes(OfficeImageExportFormat.Png, options);
```

`Fast` uses cheap heuristics and a single compression plan. `Balanced` retains useful compression without competing full-image trials. `Smallest` opts into the more expensive searches described below. All levels preserve every decoded sample, including hidden RGB under transparent pixels, and are deterministic for the same input, encoder build, and runtime. Effort controls compression work rather than image quality; it is not a strict size ordering for every image.

PNG chooses exact grayscale (including 1-, 2-, and 4-bit samples), grayscale-alpha, RGB, RGBA, or a palette of up to 256 RGBA colors. Fast and Balanced choose the layout by packed sample storage plus palette overhead, score a bounded sample of each row to select a PNG filter, and compress once. Fast uses the platform's fastest Deflate level; Balanced uses Optimal. Smallest compares compressed direct/palette layouts and adaptive/unfiltered rows, scores all five filters across each row, and uses smallest-size Deflate on .NET 8/10 (Optimal on older targets). Scratch remains row-sized, without a full filtered image.

Effort applies when `OfficePngEncodeOptions.Compression` is `Optimal`. Explicit `Fastest` compression retains unfiltered RGBA and fastest Deflate; `Stored` retains uncompressed zlib blocks. A supplied grayscale ICC profile still requires grayscale samples. PNG raster exports declare sRGB, gamma, and chromaticities; an ICC profile supplied through `OfficeRasterEncodingOptions.Metadata` is written instead, with a compatible sample layout.

The shared `OfficeRasterImage` model is eight-bit, so PNG output from it carries eight-bit samples; sixteen-bit PNG writing is not part of the public API. When the loaded file had more bits per channel, the report of `Save` has a `content-approximated` warning that names its depth, also after resizing or other edits. Black and white PBM output has no such warning. Drawing and image export convert an embedded matrix or gray color profile of a deep PNG or TIFF from its full samples and round once. Pictures whose full samples don't fit within the decoder's memory limit, and table-based (LUT) profiles, are converted from eight-bit samples.

TIFF output supports uncompressed, LZW, PackBits, and Deflate RGBA strips; LZW and Deflate use horizontal prediction by default. `OfficeTiffCompression.CcittGroup4` writes one-bit T.6 strips from opaque exact black/white pixels and rejects other input. It applies to single images, streams, and multi-page files from `pages.ToBytes(OfficeImageExportFormat.Tiff, options)` or `pages.Save("pages.tif", options)` on an `OfficeRasterFrames`. Set `OfficeRasterEncodingOptions.Metadata` to attach ICC data through the shared metadata owner.

A single TIFF picture can have up to 50 million pixels with any of these compressions except Group 4. LZW and Deflate split large pictures into strips. PackBits, the default, barely shrinks photos, so unless you set `Compression`, a picture that would need more than 128 MiB is written with Deflate. `MaxEncodedBytes` normally stops output at 128 MiB; unless you set it, a TIFF picture may use one and a half times the size of its pixels when that is more. Loading an image accepts files of up to 128 MiB, so use LZW or Deflate for large pictures that OfficeIMO reads again.

JPEG defaults to quality 85, 4:4:4 chroma, sequential scans, and optimized Huffman tables. Huffman optimization changes entropy coding without changing decoded pixels, but retains coefficients while measuring symbol frequencies. Set `OptimizeHuffman = false` for standard tables and lower coefficient memory, `Progressive = true` for progressive scans, or `Subsampling = OfficeJpegSubsampling.Y420` for smaller output with reduced chroma resolution. JFIF carries `DpiX`/`DpiY`; ICC data from `OfficeRasterEncodingOptions.Metadata` is written as APP2 segments.

TIFF `DpiX` and `DpiY` are physical DPI. To retain native centimeter density or a unitless aspect ratio, assign `OfficeTiffEncodeOptions.Resolution = new OfficeImageResolution(horizontal, vertical, unit)`. That immutable override applies to every encoded page and to streaming output. Meter values normalize to centimeters. The shared encoder retains the override until an explicitly assigned shared `DpiX` or `DpiY` selects physical DPI instead; `metadata.Resolution` supplies a snapshot directly from `OfficeImageMetadata`.

The shared encoder also writes BMP, binary PBM, TGA, and ICO with `OfficeImageExportFormat.Bmp`, `Pbm`, `Tga`, and `Icon`. BMP uses explicit RGBA masks and TGA writes a straight-alpha 32-bit image. PBM composites transparency over white and thresholds luminance into a one-bit image. ICO contains a PNG entry; `OfficeRasterFrames.ToBytes(OfficeImageExportFormat.Icon, options)` writes several images as one multi-resolution icon, with each image limited to 256 pixels on either axis.

Managed decoding accepts ASCII and binary PBM/PGM/PPM, including sixteen-bit PGM/PPM samples; indexed, grayscale, true-color, and RLE TGA; and PNG or conventional DIB icon entries. Select an ICO entry through `OfficeRasterDecodeOptions.FrameIndex`. Container inspection checks entry dimensions before allocating pixel buffers.

### Portable SVG images and text

SVG keeps non-interpolated images as embedded rasters with pixelated sampling hints. Crop, placement, opacity, and source-decoder policy stay with the shared Drawing pipeline. Pixel dimensions use the raster rounding rule; mask transfer tables and text outline strokes retain their paint semantics.

Use registered font bytes and `SvgTextAsPaths` when text should travel as outlines:

```csharp
var drawing = new OfficeDrawing(400, 100);
drawing.Fonts.Add("Body", File.ReadAllBytes("Body.ttf"));
drawing.AddText("Portable SVG", 8, 8, 384, 80,
    new OfficeFontInfo("Body", 24), wrapText: false);
var svg = drawing.ToImage(new OfficeImageExportOptions {
    Format = OfficeImageExportFormat.Svg,
    SvgTextAsPaths = true
});
File.WriteAllBytes("preview.svg", svg.Bytes);
```

The outlines have the line breaks and positions of the raster output, also for wrapped, decorated, vertical, rich, mixed-font and complex-script text. A text block stays `<text>` with its required fonts when a character has no outline in a registered font, when it uses a picture glyph, or when its script cannot be shaped. Outlines retain logical accessibility labels and links, but are not selectable SVG text. Supported already-painted runs use outlines automatically. Fonts unused by retained text are omitted, and the others are reduced to the glyphs the text needs.

### Choose lossless or lossy WebP

WebP output defaults to lossless VP8L. Fast picks between raw pixels and one predictor (sampling bands of rows on images at least 96 rows tall, the whole image otherwise) and writes one Huffman group with a short LZ77 search and a color cache when one pays. Balanced ranks seven fixed predictors on two bands of rows, then compares the best of them with raw pixels and, unless raw pixels are clearly cheaper, a predictor per 8 x 8 tile (all 14 modes) over the whole image. It adds subtract-green and cross-color transforms, chooses literals, cache hits and copies by their coded cost, sizes the color cache, and splits the image into up to 512 tiles whose Huffman groups are clustered. Smallest searches wider and keeps the smallest stream it produced, every Balanced one included; when its wider search does not fit the managed memory limit, it encodes as Balanced. Encoding needs about 40 bytes of working memory per pixel; images above four million pixels, or with less memory available, are compressed in bands of rows that share one layout, and only an image whose bands do not fit either is stored as exact literals. Effort applies only to lossless VP8L; explicit VP8 lossy output uses `Quality` separately.

```csharp
var webpOptions = new OfficeRasterEncodingOptions {
    Webp = new OfficeWebpEncodeOptions {
        Mode = OfficeWebpEncodingMode.Lossy,
        Quality = 85,
        WritePhysicalResolution = true
    }
};

using Stream webpOutput = File.Create("photo.webp");
image.Save(webpOutput, OfficeImageExportFormat.Webp, webpOptions);
```

Lossy quality ranges from 1 through 100 and defaults to 85. VP8 uses 4:2:0 chroma sampling, so quality 100 still changes color samples; alpha remains exact at every quality. Transparent output compresses alpha losslessly with the selected `Effort`, and the color of fully transparent pixels is not kept. Lossy images accept dimensions up to 16,383 pixels on either axis; lossless VP8L accepts 16,384. Invalid quality or unsupported dimensions fail explicitly. Both modes support cancellation and the shared encoded-byte and managed working-memory limits. Save an `OfficeRasterFrames` sequence to write an animation; see [animations](officeimo.core-raster-workflows.md#write-gif-and-webp-animations).

Set `OfficeRasterEncodingOptions.Webp` to pass `OfficeWebpEncodeOptions` to `ToBytes` or `Save`. WebP options omit physical resolution metadata by default. Set `WritePhysicalResolution` to `true` and supply `DpiX` and `DpiY` to include EXIF density; format-neutral encoding applies explicitly assigned shared DPI values ahead of the WebP-specific values.

### Encode AVIF

AVIF suits photos and page previews for the web: at equal structural similarity, files are roughly half the size of JPEG.

```csharp
image.Save("photo.avif", new OfficeRasterEncodingOptions {
    Avif = new OfficeAvifEncodeOptions { Quality = 80, Effort = OfficeImageEncodingEffort.Balanced }
});
```

Quality ranges from 1 through 100 and defaults to 80; its steps are close to JPEG quality for photos. Encoding takes far longer than JPEG, typically seconds per million pixels. `Effort = Fast` takes about half the time of `Balanced` for slightly larger files, and `Smallest` takes about three times as long. Color is lossy YUV 4:2:0, and pictures with text or flat graphics keep their hard edges through palettes. Set `Lossless = true` to store every sample exactly, as RGB or gray, with `Quality` ignored. Lossless WebP is usually smaller for the same picture and much faster, so choose lossless AVIF when the format is given. Sizes, metadata and other limits are in the [capability matrix](officeimo.image-export-capability-matrix.md#avif-still-image-output).

### Inspect and select frames or pages

`OfficeRasterImage.Inspect` and `TryInspect` expose one bounded inventory for static images, GIF, APNG, and WebP frames, and TIFF pages without decoding pixels. The inventory includes canvas size, count, timing, offsets, disposal, blending, loop count, and the backwards-compatible default image. `OfficeRasterImage.Load` accepts a path, bytes, or a readable stream; a seekable stream is restored to its original position. The loaded image's `DecodeInfo` reports which frame or page was selected.

```csharp
using var input = File.OpenRead("pages.tiff");
var decodeOptions = new OfficeRasterDecodeOptions {
    FrameIndex = 1,
    FrameLossPolicy = OfficeRasterFrameLossPolicy.UseSelectedFrame,
    MaxEncodedBytes = 32 * 1024 * 1024,
    MaxDecodedPixels = 20_000_000
};

OfficeRasterImage page = OfficeRasterImage.Load(input, decodeOptions, cancellationToken);
OfficeRasterDecodeInfo decodeInfo = page.DecodeInfo!;
Console.WriteLine($"Selected {decodeInfo.SelectedFrameIndex + 1} of {decodeInfo.FrameCount}");
```

Set `FrameLossPolicy` to `RejectMultipleFrames` when a static result must not discard animation frames or document pages. The frame inventory is available without decoding pixels.

The managed JPEG decoder supports eight-bit baseline and eight/twelve-bit extended sequential and progressive DCT, plus two-through-sixteen-bit Huffman and arithmetic lossless JPEG. Lossless decoding supports all seven predictors, point transforms and row-aligned restart intervals. A nonzero point transform discards source low bits and restores them as zero. Standalone decoding projects to the public eight-bit raster buffer. Lossless JPEG-compressed TIFF retains native two-through-sixteen-bit samples through alpha and color conversion. YCbCr conversion uses the native sample midpoint before eight-bit projection. TIFF retains fractional RGB through alpha unassociation and ICC conversion instead of rounding it back to the source bit depth. Sequential and progressive arithmetic JPEG support eight/twelve-bit samples, conditioning tables and restart intervals. Progressive decoding accepts spectral bands, successive approximation and DC-only previews, retaining missing coefficients as zero. Lossless arithmetic uses two-dimensional difference conditioning and bounded row history; grayscale/RGB fixtures cover all precisions and predictors. DCT JPEG-compressed TIFF retains native eight/twelve-bit samples; packed twelve-bit TIFF supports byte-aligned rows with Predictor 1.

The managed JPEG XR decoder accepts single-image tagged `.jxr`, `.wdp`, and `.hdp` containers with unsigned eight-bit gray/RGB/BGR/BGRA, unsigned sixteen-bit gray/RGB/RGBA, and finite sixteen/thirty-two-bit fixed-point or floating-point gray/RGB/RGBA pixels. It handles 4:4:4, 4:2:2, and 4:2:0 chroma with defined sampling-grid centering, spatial and frequency packet order, lossless and lossy quantization, all three overlap modes, hard and soft tiles, omitted high-frequency bands, trimmed flexbits, and interleaved or separate alpha. Premultiplied alpha becomes straight RGBA at source precision before samples are rounded to the public eight-bit buffer. Fixed-point and floating-point samples default to linear scRGB and use the shared sRGB conversion; out-of-range colors are clipped to the SDR output gamut. The container orientation is applied. Encoded bytes, padded coefficient/sample buffers, output, retained caller data, and cancellation share the Core resource limits. Embedded ICC data is available to the color-management layer; ordinary unsigned raster decoding returns device channel values. The color-management layer also decodes unsigned eight/sixteen-bit CMYK and CMYKDirect with a supplied four-component ICC profile, preserving source precision and alpha. Unprofiled CMYK does not produce approximate RGB pixels. Three-to-eight-channel unsigned eight/sixteen-bit images also require a matching ICC profile. Interleaved alpha can contain the same or fewer frequency bands than the primary plane. Non-finite samples and multiple image directories are outside this decoder contract.


### Read and edit portable image metadata

`OfficeImageMetadata` owns typed Exif values and raw XMP, ICC, and IPTC IIM profile bytes. Its arrays and snapshots own their storage. Standard tags have descriptive names; application-defined tags use their numeric identifier, TIFF representation, and directory. Scalars and arrays use .NET numeric types or `OfficeRational` / `OfficeSignedRational`.

```csharp
byte[] original = File.ReadAllBytes("photo.jpg");
OfficeImageMetadata metadata = OfficeImageMetadata.Read(original);
metadata.SetExifValue(OfficeExifTag.Software, "Photo workflow");
metadata.SetExifValue(OfficeExifTag.ExposureTime, new OfficeRational(1, 125));
metadata.RemoveExifValue(OfficeExifTag.GPSLatitude);
metadata.RemoveExifValue(OfficeExifTag.GPSLongitude);
File.WriteAllBytes("annotated.jpg", OfficeImageMetadata.Apply(original, metadata));

OfficeImageMetadataRemovalResult removal = OfficeImageMetadata.Remove(
    original, OfficeImageMetadataProfileKinds.Exif | OfficeImageMetadataProfileKinds.Xmp);
Console.WriteLine($"Found {removal.PresentProfiles}; removed {removal.RemovedProfiles}");
File.WriteAllBytes("private.jpg", removal.EncodedBytes);
```

Metadata replacement preserves JPEG entropy data, PNG image chunks, WebP image payloads, and TIFF raster encoding fields. TIFF replacement edits the primary image and retains page links; profile removal visits every page. Clearing or removing TIFF Exif retains each page's rendering orientation because changing it would change displayed pixels. The remaining orientation is exposed by `GetExifValue` and can make `HasExifProfile` true; use an explicit `SetExifValue` or `RemoveExifValue` to change that rendering field. TIFF metadata operations limit the aggregate strip, tile, and JPEG-interchange pixel references across reachable directories to 65,535. The alias check includes child directories and rejects edits that would erase pixel data. GIF supports XMP and ICC application profiles, while BMP supports V5 ICC profiles and physical density. Removing profile families from PBM/PGM/PPM or TGA returns the validated image unchanged because those formats have no defined carriers for these profile families. Unsupported carriers fail explicitly. ICC metadata edits preserve profile bytes; they do not transform pixel colors.

`OfficeImageMetadata` validates complete BMP storage before reading or editing it, including palettes, row data, RLE commands, embedded JPEG/PNG payloads, and V5 color-profile ranges. Metadata operations accept supported BMP storage layouts independently of the managed pixel decoder's narrower format support. TIFF IPTC writes use byte-typed fields to preserve exact profile lengths and trailing zero bytes.

Resolution values retain native aspect-ratio, pixels-per-inch, pixels-per-centimeter, or pixels-per-meter units when the container can represent them. `PhysicalDpiX` and `PhysicalDpiY` convert physical units to DPI and return null for an aspect ratio. JPEG, WebP, and TIFF normalize meter-based density to centimeters. TIFF encoder overloads preserve native units and aspect ratios unless the caller explicitly sets shared DPI. TIFF metadata edits retain exact rational density fields when the effective native values are unchanged. Authored TIFF/Exif rational density remains positive and accurate within one part in a trillion, or is rejected before output; its encoded numerator and denominator may differ from earlier output. JPEG replacement updates JFIF density, creates that carrier when absent, and synchronizes density in an existing Exif profile. GIF has an aspect-ratio field and no physical-density field: lossless edits require `AspectRatio`, while `PrepareForEncoding` projects resolution to that unit for GIF. Its ratio is rounded to the GIF field's representable increments. TIFF-relative opaque maker notes require the original TIFF container for lossless preservation; `RequiresOriginalTiffContainer` reports that constraint. Exporting those notes to another container requires explicitly removing or replacing the note. Superseded Exif values are erased when their storage is exclusive; aliased ranges that would erase another field or image pixels are rejected.

Use `ParseExifProfile` and `EncodeExifProfile` for metadata-only workflows. They accept and return classic TIFF Exif bytes without JPEG framing, and parsing also accepts the JPEG Exif prefix. Parsed TIFF fields preserve their original representations, including NUL-separated ASCII strings and zero-count arrays, through unrelated edits and profile export. `SetExifValue` validates new edits and requires ASCII text without embedded NULs and nonempty typed arrays. Both profile methods have cancellation-token overloads. `Clone` preserves independent edits and the original-container constraints. Metadata rewriting bounds retained inputs, profiles, stream backing growth, and the final encoded array against the Core managed working-set limit. Malformed ICC profiles are rejected before replacement. C2PA removal uses the canonical carrier inspector and retains malformed or conflicting carriers rather than treating unrelated bytes as a removable manifest.

When re-encoding pixels into another format, call `PrepareForEncoding(destinationFormat, out omittedProfiles)` before `Apply`. The returned copy contains supported profile families and reports what the destination cannot carry. For example, JPEG IPTC IIM metadata is omitted when producing PNG, while Exif, XMP, and ICC are retained. This explicit projection leaves the source metadata intact; lossless replacement still rejects unsupported profiles.

### Inspect source metadata and normalized values

`OfficeImageMetadata.Inspect` returns passive metadata evidence without editing the image or decoding pixels. It retains Exif field identities, original counts, profile-relative directory/entry/value offsets and duplicate tags. Values omitted by a retention limit keep their descriptors. `InspectExifProfile` provides the same evidence for standalone classic TIFF Exif bytes, including the optional JPEG Exif prefix.

```csharp
OfficeImageMetadataInspection inspection = OfficeImageMetadata.Inspect(File.ReadAllBytes("photo.jpg"));
foreach (OfficeExifTimestamp timestamp in inspection.Timestamps) {
    Console.WriteLine($"{timestamp.FieldName}: {timestamp.RawValue}; explicit timezone: {timestamp.HasKnownTimezone}");
}
if (inspection.GpsCoordinate is OfficeExifGpsCoordinate coordinate) {
    Console.WriteLine($"{coordinate.Latitude}, {coordinate.Longitude}");
}
Console.WriteLine($"Authored density: {inspection.Resolution.IsDeclared}");
```

Capture timestamps retain their raw date, offset and subseconds. A date without an offset, or with Exif's blank unknown-offset representation, remains a local wall-clock value with an unknown timezone; no machine timezone is assigned. The timestamp companions use the tag identities and unknown-value forms in the [CIPA Exif specification](https://www.cipa.jp/std/documents/e/DC-X008-Translation-2019-E.pdf). Fractions beyond .NET's seven-digit precision retain their source text and report truncation. GPS coordinates are derived only from complete, valid DMS rationals and cardinal references in one profile. Invalid or conflicting density carriers return no effective authored resolution, and absent density is never reported as an embedded 96-DPI value.

XMP values retain namespace URIs, RDF sequence/bag/alternative identity, item order, language and resource qualifiers. The inspector uses the shared secure XML loader and the canonical digest-bound JPEG extended-XMP assembler. Arbitrary structured RDF remains an explicit omission. `OfficeImageMetadata.InspectXmpProfile` accepts standalone packets, such as `.xmp` sidecar files. `OfficeImageMetadata.InspectIccProfile` inspects a standalone ICC profile and separates header/tag-range structural validity from support by the managed input-transform engine; a valid unsupported profile is not labeled corrupt.

`OfficeImageMetadataInspectionOptions` bounds input, profiles, retained Exif descriptors/values, XML nodes and retained XMP characters, and ICC tag descriptors. Defaults are 16 MiB of encoded input, 4 MiB per profile, 512 Exif fields, 64 KiB per Exif value, 4 MiB of retained Exif value bytes, 4,096 XML nodes, 512 XMP values and one million retained XMP characters. Diagnostics identify malformed, ambiguous, omitted and unsupported evidence. Classic Exif inspection covers the primary image, camera, GPS and interoperability directories. Additional TIFF pages/private IFD trees, proprietary MakerNote interpretation and BigTIFF field evidence remain outside this inspection profile; `OfficeImageMetadata.Read` returns the profiles, density and orientation of a BigTIFF file. Structural metadata evidence does not establish pixel integrity, authorship or cryptographic provenance.

The default XMP value ceiling is 4,096 characters and the retained ICC descriptor
ceiling is 256 tags. Options are snapshotted and require finite positive values
within their supported ceilings. An unreadable/unsupported image container or an
exceeded encoded-input limit fails the operation; cancellation propagates. Individual
profile and value-retention omissions appear in `Issues`, and oversized Exif values
can retain only their source descriptors. Check those issues before treating the
retained metadata as complete.

### HEIC and HEIF images

HEIC still-image decoding is an opt-in .NET feature. The optional [ImageIO](../Sources/OfficeIMO.Drawing.ImageIO/README.md) provider uses Apple frameworks on macOS/iOS. The caller registers it explicitly or passes it through `OfficeRasterDecodeOptions.ImageCodec`; no codec is registered automatically. Other hosts, including Windows, need a caller-supplied `IOfficeRasterImageCodec` as a workaround. Core owns bounded item/grid composition, transforms, alpha and colour conversion, stays COM-free and bundles no HEVC decoder. Without a registered codec, decoding reports `image-codec-unavailable` with `NoPlatformCodec`.

See [the raster workflows](../Docs/officeimo.core-raster-workflows.md#decode-heic-with-a-registered-codec) for decode and document-embedding examples and the [support matrix](../Docs/officeimo.image-export-capability-matrix.md#heicheif-still-images-with-an-opt-in-codec) for limits.

### Inspect and edit HEIF container metadata

`OfficeHeifMetadataReader` reads HEIF/HEIC brands, primary image dimensions and transforms,
item properties, locations, and references. Its EXIF and XMP methods read each metadata
family independently without decoding image pixels:

```csharp
using OfficeIMO.Drawing;

if (OfficeHeifMetadataReader.TryReadInfo("photo.heic", out OfficeHeifImageInfo? info)) {
    Console.WriteLine($"{info!.Width}x{info.Height}; EXIF: {info.HasExif}");
}

if (OfficeHeifMetadataReader.TryReadExifProfile("photo.heic", out OfficeImageMetadata? exif) &&
    exif != null) {
    exif.SetExifValue(OfficeExifTag.Software, "Photo workflow");
    bool saved = OfficeHeifMetadataReader.TryWriteExifProfile("photo.heic", "annotated.heic", exif);
}
```

Metadata reads and writes select the unique `cdsc` item associated with the `pitm` primary
image, regardless of item declaration order. A sole unassociated item remains supported for
older containers. Multiple possible items, or an item associated only with another image,
are not selected. `TryReadInfo` retains every declared item; `ExifItem` and `XmpItem` identify
the selected items or are null when selection is ambiguous. Truncated item, reference,
location, or property-association collections return `false` without partial information.

Byte-array overloads return independently owned output. Stream readers start at the current
position, restore seekable streams, and leave them open. `HasExifItem` and `HasXmpItem` report
declared items even when no readable payload is located. The writer replaces or clears an
existing single absolute extent within an `mdat` payload; null metadata clears the item.
It does not create missing items or rewrite item-data-box, external, derived, or multi-extent
storage. Shared extents are rejected so clearing old metadata cannot erase image pixels or
another item. Replacement bytes occupy a framed `mdat` box; unchanged sibling payloads are
preserved.

Protected items and XMP items with a nonempty MIME content-encoding declaration remain
visible through the info and presence APIs. Their payload reads and writes, including
clearing, return `false`; independent edits to another family leave their bytes unchanged.
Core does not provide a HEIF decryption or content-decoding fallback.

XMP reads reject malformed UTF-8, and XMP writes reject strings containing unpaired UTF-16
surrogates. Independent EXIF edits preserve an unreadable XMP sibling as bytes. A valid new
XMP packet can replace a malformed existing packet through the direct writer API.

Input and output are bounded to 128 MiB, individual metadata/property payloads to 16 MiB,
declared item collections to 4,096 entries, and parser work to 65,536 records. Operations
include known caller stream backing and supplied XMP strings in the managed working-set budget and observe
cancellation during parsing and preparation. Rejection or cancellation during
preparation leaves source bytes and an existing output file untouched. File writers stage
the complete output beside the destination and atomically replace it, so a failed staging
write preserves the existing file. This metadata API does not provide HEIF pixel decoding or encoding.

### Save image files atomically

Use `OfficeRasterImage.Save(path, options, cancellationToken)` or `SaveAsync` to encode an
image in the format named by the file extension and save it; `OfficeRasterFrames.Save` does
the same for TIFF pages and icon entries. Both stage output in the destination directory,
then create or atomically replace the final file. They reuse Core's shared file commit owner
and fail explicitly if atomic replacement is unsupported. A missing or unknown extension, or
`.svg`, throws `NotSupportedException`. Staging failures and cancellation observed before
commit preserve an existing destination; failed staging files are removed when the
filesystem permits cleanup.

Saving observes cancellation during encoding, staging, and immediately before commit. Once
final replacement begins, it can finish even if cancellation is requested. Atomic replacement
protects readers from partial output; it does not promise power-loss durability.

### Optimize encoded images for a placement

`OfficeImageOptimizer` resizes and re-encodes a static raster image for the pixel bounds where it will be used. New files have eight bits per channel: a deeper picture that already fits is returned unchanged unless you set `OutputFormat`, and any other rewrite of it adds a `content-approximated` entry to `Metadata.Diagnostics`.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

byte[] source = File.ReadAllBytes("photo.jpg");
var request = new OfficeImageOptimizationRequest(1200, 800) {
    OutputFormat = OfficeImageFormat.Jpeg,
    JpegQuality = 82,
    JpegSubsampling = OfficeJpegSubsampling.Y420,
    JpegProgressive = true,
    JpegOptimizeHuffman = true,
    ResamplingMode = OfficeRasterResamplingMode.Lanczos3,
    ResamplingColorSpace = OfficeRasterResamplingColorSpace.LinearLight,
    MetadataPolicy = OfficeImageMetadataPolicy.SelectiveCopy,
    MetadataSelection = OfficeImageMetadataKinds.Exif |
                        OfficeImageMetadataKinds.Xmp |
                        OfficeImageMetadataKinds.Icc |
                        OfficeImageMetadataKinds.Orientation |
                        OfficeImageMetadataKinds.Resolution
};

OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(source, request, "photo.jpg");
File.WriteAllBytes("photo.optimized.jpg", result.Bytes);
Console.WriteLine($"{result.Status}: {result.BytesSaved} bytes saved");
Console.WriteLine($"Metadata lost: {result.Metadata.Lost}");
```

The request preserves aspect ratio, avoids upscaling, keeps the original when re-encoding is not smaller, and retains source DPI by default. `ResamplingMode` defaults to premultiplied-alpha bilinear sampling; choose `Area` for coverage-correct downsampling or `Lanczos3` for a sharper high-quality filter. Filtering remains in encoded sRGB by default. Select `LinearLight` when the workload benefits from physically linear color averaging and accepts its additional cost. Set `OutputDpiX` and `OutputDpiY` to override density. Output can be PNG, JPEG, TIFF, or WebP; use `PngCompression`, the JPEG quality/subsampling/progressive/Huffman settings, or `TiffCompression` and `TiffPredictor` for the selected format.

`MetadataPolicy` can preserve, strip, or selectively copy EXIF, XMP, ICC, orientation, comments, and resolution categories. A JPEG-to-JPEG rewrite preserves selected EXIF, standard single-packet XMP, and ICC bytes, applies embedded orientation to pixels, and neutralizes the copied orientation value. Adobe extended XMP is not copied during re-encoding; when selected XMP includes extension segments, the result reports XMP in `Lost`. The result reports `PolicyApplied`, `Preserved`, `Normalized`, `Stripped`, and `Lost`; unsupported or undecodable input returns the original bytes with `PolicyApplied = false`, and a required strip or selective-copy rewrite is never replaced by the metadata-bearing original merely because it is smaller. Metadata that has no safe output carrier is reported as loss rather than silently claimed as preserved; the optimizer doesn't convert ICC colors itself; `OfficeIccRasterConverter.TryConvertToSrgb` does that when you call it. Animated and multi-page input is rejected so optimization never silently drops frames or pages.

Every image export plans its raster size before allocating pixels. It combines the caller's `MaxRasterPixels` with renderer and encoder dimension/pixel limits, then either reduces scale with `IMAGE_RASTER_SCALE_REDUCED` or throws `OfficeLimitExceededException`, according to `RasterOverflowBehavior`. A reduced scale also reduces the encoded density, so safety limits preserve the document's physical size. Explicit top-level `DpiX`/`DpiY` values apply across formats; when those values are not assigned, format-specific PNG, JPEG, and TIFF density remains authoritative. Drawing's managed PNG and APNG, JPEG, unsigned 8/12/16-bit or finite floating 16/24/32/64-bit grayscale/RGB/RGBA/device-CMYK TIFF and 8-bit palette TIFF, uncompressed BMP, composited GIF, and ordinary lossless VP8L and lossy VP8 WebP paths (including raw or lossless-compressed separate alpha planes) enforce encoded-payload and decoded-pixel guards. TIFF accepts both byte orders, chunky or planar strips and tiles with uncompressed, LZW, PackBits, or Deflate payloads and integer or floating-point horizontal prediction; sample and associated-alpha precision is retained until eight-bit RGBA output or ICC conversion. Packed twelve-bit samples require Predictor 1. Mixed component widths and reversed bit order outside CCITT are rejected; arbitrary page selection and bounded multi-page writing use the same page contract. Floating TIFF values are normalized device components, with explicit ICC conversion when supplied and clipping to the SDR range at output; they do not implicitly declare linear scRGB or request automatic scientific-data rescaling. Non-finite color or alpha samples are rejected; unspecified extra channels and tile padding are ignored. TIFF also supports packed grayscale/palette samples, CCITT T.4/T.6 including the optional uncompressed mode, and baseline eight-bit, Huffman/arithmetic extended-sequential eight/twelve-bit or Huffman/arithmetic lossless two-through-sixteen-bit JPEG payloads. Bounded legacy compression-6 interchange images and table-pointer scans retain the eight/twelve/sixteen-bit contract; see the [TIFF support and qualification boundaries](../Sources/OfficeIMO.Xps/SUPPORT.md). BigTIFF files decode the same pixels through their 64-bit offsets. Unsupported JPEG-in-TIFF processes remain caller-codec boundaries. Set `OfficeImageExportOptions.ImageCodec` to an `IOfficeRasterImageCodec` to decode the remaining formats in your application. Export reports `IMAGE_SOURCE_DECODED_BY_CALLER_CODEC` when that codec succeeds; if neither Drawing nor the application can decode a source image, it returns a visible placeholder and `IMAGE_SOURCE_DECODE_FALLBACK` instead of allowing the renderer to omit the image silently.

Format image operations share the same export options. Set `MaxOutputWidth` and `MaxOutputHeight` to cap raster and SVG output without enlarging smaller content. Format-specific options carry the remaining rendering settings. Batch limits, cancellation, progress and `RenderTimeout` apply to the complete operation, including streaming saves. Each batch result reports its zero-based `SequenceIndex`; `SequenceCount` is populated when the total is known before streaming or after materializing the complete result list.

### Managed multilingual shaping

Raster output shapes complex text with `OfficeManagedTextShapingProvider.Instance`, which uses the font programs in Core without another runtime dependency. Set `TextShapingProvider` on the shared image-export options to use another shaper, and optionally `TextShapingLanguage`. Its horizontal static TrueType and OpenType/CFF profile covers font-selected Arabic joining forms, required lam-alef ligatures, contextual substitutions and mark attachment, together with Hebrew and Latin combining marks. The font's script and language features select the actual glyphs; family names alone do not establish shaping support.

The shared owner applies every GSUB and GPOS lookup flag, including GDEF mark-attachment classes and mark filtering sets, and reads contextual and chained-contextual rules in all three formats. It positions mark-to-base, mark-to-ligature (per ligature component) and mark-to-mark attachments, cursive attachment with its right-to-left flag, and supported pair adjustments. Joining controls affect Arabic context; CGJ retains its mark-ordering boundary. Retained nonpainting controls have zero advance and use a verified blank glyph. Font-directed canonical composition and Arabic mark ordering preserve the complete original Unicode source. A base and its marks compose only as far as the font covers the composite, so a font without `Ǻ` shapes `A` + ring + acute as `Å` with an attached acute. Composition follows the native shaping profile and can cross a lower-class intervening mark, so this is not a claim of complete UAX #53 conformance.

A supported font lookup can legitimately have no applicable parent anchor. The managed profile then retains that mark's zero advance and nominal font position instead of inventing an attachment. This interpreted font-directed no-op is distinct from an unavailable or unsupported lookup.

Drawing passes the selected font bytes, collection face, variation coordinates, direction, language, cancellation token and source mapping to providers. Measurement and painting share the admitted glyph run. Retained text can be divided only at complete logical source clusters, keeping each source position owned once even when normalization, ligatures or continuation glyphs change the glyph count.

Variation sequences listed in a static font's cmap format 14 select their glyph, and variation selectors are skipped when matching ligatures, so fully-qualified and unqualified emoji sequences reach the same ligature. The multilingual mark profile is bounded to static fonts and supported GSUB/GPOS lookups, with cancellation and request-wide work limits. A placement-only adjustment to a mark composes with its anchor in LookupList order, as emoji fonts use to place ZWJ family members; some other compositions that combine mark attachment with separate adjustments to a mark are declined when their ordered result cannot be retained. Font-directed Latin under a bidi override that reverses its natural glyph order is declined until that lookup order is qualified. Nested contextual lookups apply in the order the rule lists them, each with its own flags and on the result of the one before it. Default Latin ligatures follow the flags of their lookups too, and Latin beside Arabic in one font takes the ligatures and pair adjustments of its own script. Fonts with exceptionally large lookups, such as Gulzar, are declined. The profile forms the syllables of the nine main Indic scripts, Sinhala, Thai, Lao, Khmer and Burmese with TrueType fonts. Hinting adjustments on anchors are ignored, and an enclosing mark such as a keycap that has no anchor is centered on its character in TrueType fonts. Variation anchors, feature variations, other scripts that need syllable processing and true vertical shaping require another qualified provider. Existing nominal simple-Latin variable-font behavior retains its separate selected-instance contract, including complete nonpainting control source. A variable font whose layout cannot vary, with GSUB and no GPOS or feature variations, takes the same substitution route with nominal advances, so its emoji sequences reach their ligatures while the selected instance keeps its own metrics. A declined complex run keeps diagnosed fallback rather than being recorded as complete shaping; `IMAGE_TEXT_SHAPING_FALLBACK` is an approximation and `LossPolicy = OfficeLossPolicy.Fail` rejects it. The optional `OfficeIMO.Drawing.HarfBuzz` provider remains available for broader OpenType shaping.

### Deterministic text measurement

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var measurer = OfficeTextMeasurer.Create();
var style = measurer.CreateStyle(new OfficeFontInfo("Aptos", 11, OfficeFontStyle.Regular));
OfficeTextMetrics metrics = measurer.Measure("Quarterly report", style);

if (metrics.WidthPixels > 240) {
    Console.WriteLine("The label needs wrapping or a smaller font.");
}
```

### Language-pattern hyphenation

`OfficeTextHyphenationPatterns.GetBreakpoints(token, language)` returns optional UTF-16 breaks in
the original word using embedded US English (`en-US`, alias `en`) or reformed German (`de-DE`,
aliases `de`, `de-1996`, `de-DE-1996`) resources. It preserves case, surrounding punctuation and
Unicode source offsets. The resources enforce two letters before a break, and three after it for
US English or two for German. Empty/unsupported tags, internal punctuation, digits and tokens
longer than 512 UTF-16 code units produce no automatic breaks. Other regional English and German
spelling tags are unsupported.

```csharp
using OfficeIMO.Drawing;

IReadOnlyList<int> breaks = OfficeTextHyphenationPatterns.GetBreakpoints("representation", "en-US");
// 3, 5, 8, 10; the caller decides which permitted break fits the line.
```

Renderers can use the same Core result through their existing hyphenation callbacks. The explicit
`OfficeTextHyphenationLexicon` remains available for application-owned dictionaries. Embedded
resources are versioned in `Typography/Hyphenation/manifest.json`; their copyright and permission
notices are retained in [the third-party notices](../Sources/OfficeIMO.Core/THIRD-PARTY-NOTICES.md).

### Reusable ink

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var stroke = new OfficeInkStroke {
    Color = OfficeColor.Crimson,
    Width = 2.2,
    Height = 2.2,
    Bias = OfficeInkBias.Handwriting,
    RecognizedText = "hello"
};
stroke.AddPoint(8, 30, 0.35)
      .AddPoint(60, 12, 1.0)
      .AddPoint(120, 36, 0.55);

var ink = new OfficeInkDocument().Add(stroke);
OfficeDrawing inkDrawing = OfficeInkRenderer.Render(ink, width: 140, height: 60);
```

The model keeps sampled geometry, normalized pressure, pen dimensions and tip shape, transforms, handwriting/drawing bias, language, and recognition alternatives. A format adapter decides how those values map to native storage.

### Structured math

```csharp
using OfficeIMO.Drawing;

OfficeMathExpression expression = OfficeMath.Fraction(
    OfficeMath.Row(
        OfficeMath.Identifier("x"),
        OfficeMath.Operator("+"),
        OfficeMath.Number("1")),
    OfficeMath.Radical(OfficeMath.Identifier("y")));

string mathMl = OfficeMathMarkup.ToMathMl(expression);
string latex = OfficeMathMarkup.ToLatex(expression);
OfficeDrawing mathDrawing = OfficeMathRenderer.Render(expression);
```

Supply a math font when equations need its OpenType MATH spacing, glyph variants,
or stretch assemblies:

```csharp
var mathOptions = new OfficeMathRenderOptions {
    Font = new OfficeFontInfo("Document Math", 24D),
    Scale = 144D / 72D
};
mathOptions.Fonts.Add("Document Math", File.ReadAllBytes("document-math.otf"));
OfficeDrawing equation = OfficeMathRenderer.Render(expression, mathOptions);
```

`PreferFontMathMetrics` is enabled by default. Available MATH constants, italic corrections,
accent positions, math kerning, variants and assemblies guide layout; missing data uses
the existing geometric fallback. Set the option to `false` to use the caller's script and
rule settings. Font size is in points and `Scale` is the number of drawing units per point. Optical-size
selection and font tracking use the authored point size for both measurement and paint.
Fonts are caller supplied; OfficeIMO.Core does not ship a math font or require a native
rendering engine.

MathML `mo` tokens retain explicit `prefix`, `infix`, or `postfix` form and
independent `lspace`/`rspace` values in `em`, `px`, `%`, or unitless zero. In ordinary
rows, form is inferred from the first and last non-space-like children when it is
not authored; an only child uses infix form. A finite dictionary covers selected
arithmetic, relation, fence, and punctuation operators; other entries use a
deterministic fallback. Percentages scale each side's dictionary spacing, `em`
uses the token's font size, and standalone rendering converts CSS pixels through
`Dpi / 96`. Side spacing is applied outside a stretched glyph. Negative lengths,
other units, and CSS expressions are outside this grammar. The full operator
dictionary and embellished-operator contexts remain outside this subset. Scalar
accent and bar operands retain these attributes when serialized back to MathML.
A composite accent operand containing authored operator presentation fails with
`DRAWING_MATH_OPERATOR_PRESENTATION` because the scalar accent model cannot
preserve its separate operators.

Word OMML writing rejects expressions retaining authored operator form or side
spacing with `NotSupportedException`; retain MathML and use the shared renderer
when those values must survive. Native OneNote writing rejects those properties
with `ONENOTE_WRITE_MATH_LOSS`.

`OfficeMathMarkup.FromLatex` reads the LaTeX and amsmath commands used in Markdown and notebooks:

- Greek letters, relations, arrows, large operators, dots and other symbols, with `\not` for the negated ones.
- `\mathbb`, `\mathcal`, `\mathfrak`, `\mathbf`, `\mathrm`, `\boldsymbol`, `\bm`, `\text` and the other letter styles.
- Fractions, binomials, roots, scripts, primes, accents, braces and lines over or under, boxes, stacked symbols and arrows with labels.
- `\cancel`, `\bcancel` and `\xcancel` to cross something out, and `\phantom`, `\hphantom`, `\vphantom` and `\smash`, also with `[t]` or `[b]`, to keep or drop its space.
- Function names, `\operatorname`, `\limits` and `\nolimits`, `\left`, `\middle`, `\right` and the `\big` family.
- Matrix, `array`, `cases`, `aligned`, `gathered`, `split`, `equation`, `align`, `gather` and similar environments, with `\tag`.
- Colors with `\color` and `\textcolor`, and spaces with `\quad`, `\,`, `\hspace` and the like.

A command or environment it doesn't know, such as `\cancelto`, or a formula that isn't complete raises a `FormatException`, so nothing is replaced by the wrong symbol. `array` columns can be aligned but have no rules. `\big` delimiters grow with the formula instead of having a fixed size, and Word draws them at their normal size.

The same immutable expression tree feeds native OneNote math and Word OMML adapters. The shared model includes right and left scripts, centered upper/lower limits, built-up and slashed fractions, delimiter lists, stacks, matrices, equation arrays, n-ary operators, accents, bars, boxes, diagonal strikes, and phantoms. OneNote maps all of those structures natively. Word maps the lossless OMML subset and writes `Stack` and `StretchStack` as equation arrays that read back as stacks. Drawing owns the AST, portable markup, measurement, and visual layout; each document package owns only its native codec. MathML and LaTeX parsing default to a nesting limit of 128 and expose bounded overloads; excessive nesting fails with `OfficeMathParseException.Code == "DRAWING_MATH_DEPTH"`.

## Find a conversion package


Use `OfficeConversionCapabilityCatalog` when an application needs to discover the package and public API for a source-to-target conversion. Each route includes accepted extensions, its fidelity model, the result type that carries diagnostics, and whether the route is available in the browser converter.

```csharp
using OfficeIMO;

foreach (OfficeConversionCapability route in
         OfficeConversionCapabilityCatalog.FindBySourceExtension(".docx")) {
    Console.WriteLine($"{route.Id}: {route.PackageId} -> {route.TargetExtension}");
}
```

`OfficeIMO.Core` describes these routes but does not execute them. Add the package named by `PackageId`, call the API shown by `Api`, and inspect the returned result or report before accepting the output.

## Examples


### Build a reusable vector scene

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var drawing = new OfficeDrawing(width: 420, height: 180)
    .AddShape(new OfficeShape {
        Kind = OfficeShapeKind.Rectangle,
        Width = 420,
        Height = 180,
        FillGradient = OfficeLinearGradient.Horizontal(
            OfficeColor.Parse("#F8FBFF"),
            OfficeColor.Parse("#EAF4FF")),
        StrokeColor = OfficeColor.Parse("#B7D7F5"),
        StrokeWidth = 1
    }, x: 0, y: 0)
    .AddText("OfficeIMO.Drawing", 20, 18, 380, 32,
        new OfficeFontInfo("Aptos", 18, OfficeFontStyle.Bold),
        OfficeColor.Parse("#1F2937"),
        OfficeAlignment.Left)
    .AddShape(OfficeShape.RoundedRectangle(140, 44, 10), 20, 86)
    .AddText("Shared vector intent", 34, 98, 240, 24);

OfficeDrawingQualityReport report = OfficeDrawingQualityAnalyzer.Analyze(drawing);
// Compare the same scene with a smaller delivery canvas without changing it.
OfficeDrawingQualityReport target = OfficeDrawingQualityAnalyzer.Analyze(drawing, 200, 200);
if (report.HasIssues) {
    foreach (var issue in report.Issues) {
        Console.WriteLine($"{issue.Kind}: {issue.Message}");
    }
}
```

`OfficeClipPath.Path(width, height, commands, fillRule)` retains path offsets and
control points within a declared canvas. Use it for inset masks whose coordinates
must stay aligned with an image or drawing. `Scale` scales that canvas and its
coordinates together. The content-sized `Path(commands,
fillRule)` overload derives its dimensions from the occupied bounds and moves
those bounds to the local origin.

### Render paragraphs with independent formatting

`OfficeRichTextRun.WithLanguageId(uint?)` carries an optional 16-bit native Windows
language identifier, for example `run.WithLanguageId(1033)` for English (United
States). Copies, text casing, drawing tint/scale, flow and measured segments retain
it; differently tagged runs remain separate segments. Null leaves the annotation
unspecified. Document adapters define its native effect; this does not enable
language-specific hyphenation in shared layout. Publisher preserves an imported
language override when a replacement leaves its language unspecified.

`AddRichTextParagraphs` keeps paragraph alignment, margins, indentation and line spacing in one text frame. SVG, raster and PDF measure the paragraphs at render time with the drawing's configured fonts.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var drawing = new OfficeDrawing(300, 160).AddRichTextParagraphs(new[] {
    new OfficeRichTextParagraph(new[] {
        new OfficeRichTextRun("Invoice ", OfficeLength.Points(16), OfficeColor.Black),
        new OfficeRichTextRun("approved", OfficeLength.Points(16), OfficeColor.Parse("#167A36"), bold: true)
    }, OfficeAlignment.Center, OfficeLineSpacing.Exact(OfficeLength.Points(24))),
    new OfficeRichTextParagraph(new[] {
        new OfficeRichTextRun("Ready for payment", OfficeLength.Points(12), OfficeColor.Black)
    }, lineSpacing: OfficeLineSpacing.Multiple(1.4), margins: new OfficeTextPadding(8, 6, 8, 0))
}, 10, 10, 280, 140, padding: new OfficeTextPadding(6, 6, 6, 6));
```

`OfficeLineSpacing.Exact` applies one height to every visual line, `OfficeLineSpacing.AtLeast` sets a minimum height, and `OfficeLineSpacing.Multiple` scales each line's text extent. Leave `lineSpacing` unset for the shared default. Hard line breaks continue the paragraph's indentation; a new paragraph restarts it. Adjacent vertical margins are added. The method snapshots caller collections and rejects inputs beyond 100,000 UTF-16 characters or 4,096 runs, counting paragraph separators. Layout omits paragraphs whose horizontal margins consume the frame, then continues with later paragraphs. Lines beyond the frame height are omitted; condensed line spacing can let glyph ink extend outside the line box. It does not infer native document auto-sizing.

The overload with `OfficeTextAreaAlignment` positions the whole paragraph block independently of paragraph alignment. `FullWidth` preserves the default frame width. `Left`, `Center` and `Right` use the widest measured line, including paragraph margins, and anchor that intrinsic area inside the padded frame. Shorter lines keep their paragraph alignment within it. Wrapping is measured once at the authored frame width; anchoring retains those line breaks. With `wrapText: false`, an oversized centered or right area can extend beyond either side of the frame.

```csharp
var anchored = new OfficeDrawing(300, 100).AddRichTextParagraphs(new[] {
    new OfficeRichTextParagraph(new[] {
        new OfficeRichTextRun("Longer heading\nShort", OfficeLength.Points(12), OfficeColor.Black)
    }, OfficeAlignment.Right)
}, 10, 10, 280, 80, OfficeTextAreaAlignment.Center, wrapText: false,
    padding: new OfficeTextPadding(12, 4, 9, 4));
```

Use `OfficeTextParagraphLabel` to style and position a list label independently of its body:

```csharp
var label = OfficeTextParagraphLabel.InBox(
    new OfficeRichTextRun("1.", OfficeLength.Points(12), OfficeColor.Black),
    position: 0, minimumWidth: 24, alignment: OfficeAlignment.Right,
    minimumDistance: 4);
var item = new OfficeRichTextParagraph(
    new[] { new OfficeRichTextRun("A body that can wrap", OfficeLength.Points(12), OfficeColor.Black) },
    label, margins: new OfficeTextPadding(24, 0, 0, 0));
```

`InBox` expands a minimum-width label box when necessary. `AtPosition` aligns at an anchor and follows the label with a declared text position, one measured space, or no separator. Labels appear once on the first line, including items with empty body text, and contribute to automatic line height and shared character/run limits. Wrapped body text uses the paragraph's continuation indentation. A label that exceeds the content rectangle's right edge or right margin is omitted as a whole and marks the layout as clipped; logical text and body insets remain intact. Positions are measured from the text frame's content rectangle before render scaling; native tab-stop selection is the caller's responsibility.

Use `WithTabStops` to position tabbed fields with the same measurements in SVG, raster and PDF:

```csharp
var prices = new OfficeRichTextParagraph(new[] {
    new OfficeRichTextRun("Item\t123.45", OfficeLength.Points(12), OfficeColor.Black)
}).WithTabStops(new OfficeTextTabStops(new[] {
    new OfficeTextTabStop(180, OfficeTextTabAlignment.Character, ".").WithLeader(".")
}, defaultInterval: 36));
```

Stops support left, center, right and character alignment. Field measurement extends to the next tab or hard break across styled runs; an absent delimiter aligns the field's end. An aligned field that would overlap preceding content consumes its stop with zero advance. Default stops repeat on the interval grid beyond the last explicit stop. Positions are relative to the paragraph's inner left margin; `origin` changes that reference point. Leading and consecutive tabs advance normally, and hard breaks reset the line position.

Tabbed lines keep their fixed grid by default. Use `WithParagraphAlignment()` on the tab settings to move each tabbed line as a whole with the paragraph's center or right alignment; `AlignWithParagraph` reports this choice. Field alignment within the line is preserved, and tabbed lines are never justified. Pass `false` to restore the fixed grid. Plain lines retain paragraph alignment with either setting.

Soft wraps use continuation indentation; a tab beyond the frame marks layout as clipped and retains the following text without an unbounded gap. Paragraphs without tab settings retain legacy space expansion. Settings snapshot at most 256 unique stops and survive scaling, scene cloning and tinting; logical text retains the tab characters.

`WithLeader` returns an independent stop that repeats one non-control Unicode scalar in its measured gap. Pass `null` to remove it; whitespace leaves a blank gap. Leader paint uses the tab run's font and formatting, measures the complete repeated run, and retains the following field's anchor. Scaling and frame fitting retain the leader. A text-frame layout generates at most 100,000 UTF-16 characters of leader paint across all paragraphs; exhausting that budget marks clipping while retaining spacing and body text. Frame fitting does not shrink body text merely because leader paint reaches this limit. The logical model contains the original tabs; SVG, raster and PDF paint the generated glyphs.

Use `WithLeaderStyle` for separate textual formatting:

```csharp
var styledStop = new OfficeTextTabStop(180).WithLeader(".").WithLeaderStyle(
    new OfficeTextTabLeaderStyle(fontSizeFactor: 1.5, color: OfficeColor.Blue, italic: true));
```

Unspecified properties inherit each actual tab run, including font family, bold/italic state, decorations and baseline. `fontSize` accepts an `OfficeLength`, overrides the relative multiplier and follows drawing scale and frame fitting. Color includes alpha by default; `inheritOpacity: true` keeps the active run's alpha, and an explicit `opacity` overrides either source. A transparent background override clears inherited background paint. The style is immutable, survives cloning and tinting, and has no effect on line leaders or a blank SPACE leader. Editing the glyph preserves its style; passing null to `WithLeaderStyle` removes only the formatting overrides. Unrepresentable relative font sizes suppress leader paint, report clipping and retain the body and tab advance.

Use `WithLineLeader` for vector paint that adds no characters to extracted text:

```csharp
var ruledStop = new OfficeTextTabStop(180).WithLineLeader(
    new OfficeTextTabLineLeader(OfficeTextTabLineLeaderStyle.DotDash,
        doubleLine: true, width: OfficeLength.Points(0.75), color: OfficeColor.Blue));
```

Line leaders support solid, dotted, dash, long dash, dot dash, dot dot dash and wave patterns, with optional parallel double lines. `None` retains a blank gap. A null color uses the tab's active text color. An absolute `width` accepts an `OfficeLength` and follows drawing scale; otherwise `widthFontFraction` follows the active rendered font size, including frame fitting. Patterns and their painted bounds share one layout plan across SVG, raster and PDF. A declared `LeaderText`, including SPACE, takes precedence; each editing method preserves the other declaration, and null clears only its own kind. Vector paint is bounded to 8,192 vertices per tab and 100,000 per text frame. Truncation reports clipping and retains field positions and body font sizes. Pattern spacing and wave outlines are an approximation profile, not a promise of identical typography across native producers.

Affine effect groups contribute their transformed child bounds, not the dimensions
of their temporary rendering buffers. Empty groups do not create overflow findings.

### Render a chart snapshot to drawing primitives

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;

var snapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
        new[] { "Q1", "Q2", "Q3", "Q4" },
        new[] {
            new OfficeSeries("Revenue", new[] { 10d, 18d, 24d, 30d }),
            new OfficeSeries("Forecast", new[] { 12d, 19d, 25d, 33d })
        })) {
    Name = "RevenueChart",
    Title = "Revenue by quarter",
    Width = OfficeLength.Points(420),
    Height = OfficeLength.Points(260)
};

OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(snapshot);

foreach (var issue in OfficeDrawingQualityAnalyzer.Analyze(chartDrawing).Issues) {
    Console.WriteLine(issue.Message);
}
```

Set a legend frame fill and outline through the shared chart style:

```csharp
var framedStyle = new OfficeChartStyle {
    LegendBackgroundColor = OfficeColor.Parse("#FFFFFF"),
    LegendBorderColor = OfficeColor.Parse("#375A7F"),
    LegendBorderWidth = OfficeLength.Points(1)
};
OfficeDrawing framedChart = OfficeChartDrawingRenderer.Render(snapshot with { Style = framedStyle });
```

The background and border are optional; the border width must be positive.
`OfficeChartRenderOptions.Style` and `Layout` replace the snapshot's own style and layout for one render.
These settings style the chart legend frame in shared static renders.

Use `layout with { SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0, maximum: 1,
majorUnit: 0.2, numberFormat: "0%").WithTitle("Completion rate") }` for an independent secondary value-axis scale and title.
Updating the scale without `WithTitle` preserves an existing native title; `WithTitle(null)` removes it explicitly.
Use optional `majorTickMark` and `minorTickMark` settings to select independent tick appearance.
The returned layout preserves the primary axis settings and leaves the original layout unchanged.
Bounds must be finite and ordered; tick units must be positive.
Explicit numeric bounds clip line, area, and scatter series paint to the plot; points outside the range
do not gain false edge markers or labels. Data labels for visible points can extend beyond the plot.

### Style individual chart points

Use `OfficeSeries.SeriesStyle` for independent series fill and outline paint, and
`PointStyles` for overrides aligned with the series values. Both use `OfficeChartPointStyle`.
For example, `SeriesStyle = new OfficeChartPointStyle(noFill: true,
outlineColor: OfficeColor.Red, outlineWidth: OfficeLength.Points(2), showOutline: true)` draws an unfilled area,
column or bubble with a visible red outline. Point fills override inherited no-fill; outline-only
point overrides keep the series fill policy. Line series use outline paint for their connecting
line; their marker paint remains independent.
A `with` expression copies a series and keeps its data and other settings. A null entry inherits the point
colour; an explicit no-fill style leaves an outlined slice visible without changing its value.

```csharp
var status = new OfficeSeries("Status", new[] { 8d, 2d, 1d }) {
    PointStyles = new OfficeChartPointStyle?[] {
        new(fillColor: OfficeColor.Parse("#168A56")),
        new(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: OfficeLength.Points(2),
            outlineJoin: OfficeStrokeLineJoin.Round),
        new(hatch: OfficeChartHatchPattern.WideForwardDiagonal,
            hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black)
    }
};
```

Hatches support horizontal, vertical, forward diagonal, backward diagonal, cross,
diagonal cross, and wide forward diagonal strokes. Their default background is white;
set `fillColor` to choose another background. Outline widths use points; joins can be
round, bevel, or miter. `showOutline: false` hides the outline explicitly.
The renderer clips hatches to slice, bar, and marker geometry and styles category legend
swatches with the same appearance. Per-point area styling is not applied by static rendering;
image and PDF exports report a `chart-approximation` diagnostic and keep the opaque series fill.
An area series with no native outline renders without a connecting line.

### Pie and doughnut geometry

Set `OfficeChartSnapshot.RadialLayout` to an `OfficeChartRadialLayout` to choose the first slice boundary and doughnut hole. Rotation is clockwise
from the top, from 0 through 360 degrees; hole size is an inner-to-outer diameter
percentage from 10 through 90, with a default of 50.

```csharp
var series = new OfficeSeries("Status", new[] { 7d, 3d }) { PointExplosions = new[] { 25, 0 } };
var data = new OfficeChartData(new[] { "Complete", "Pending" }, new[] { series });
var snapshot = new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
    Name = "Status",
    Width = OfficeLength.Points(400),
    Height = OfficeLength.Points(300),
    Layout = new OfficeChartLayout { ShowLegend = false },
    RadialLayout = new OfficeChartRadialLayout(firstSliceAngleDegrees: 90, doughnutHolePercent: 70)
};
OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
```

Multiple doughnut series form contiguous rings, starting with the first series at the
inside. `PointExplosions` offsets selected pie or doughnut slices by a percentage
of their radius while preserving their native editable point records in Word,
PowerPoint, and Excel. Supply one value per point, from 0 through 400; an explicit
zero resets an earlier offset. The renderer keeps exploded slices within the chart
frame and moves their value-label anchors with them. For outside labels, set
`showDataLabels: true`, select the label contents, and use
`dataLabelPosition: OfficeChartDataLabelPosition.OutsideEnd` in `OfficeChartLayout`.
The renderer reserves side gutters, separates labels on each side and connects
them to visible slices. Call `layout with { ShowDataLabelLeaderLines = false }` to omit the lines.
For multi-series doughnuts, leaders work when `DataLabelSeriesIndexes` selects only the
outer ring. Disable leaders if labeled inner rings would send lines through outer rings.
Imported Word, PowerPoint and Excel charts retain that native line setting in
their static chart snapshots. A frame too narrow or short to fit every outside
label reports an unsupported layout instead of overlapping or dropping labels.
For imported pie and doughnut charts, the first six `varyColors` points use
the document theme colors from a direct, untransformed modern chart color
style, or theme accents for an unstyled/classic style 2 chart. Native point
fills take precedence. Transformed color styles and longer sequences still
need producer-specific proof.

### Load first-party font programs for renderers

```csharp
using System.Collections.Generic;
using System.IO;
using OfficeIMO.Drawing;

if (OfficeTrueTypeFont.TryLoadDefault(out OfficeTrueTypeFont? font)) {
    Console.WriteLine("The default font is available.");
}

var embedded = new OfficeFontFaceCollection {
    FontVariationResolver = request => request.FamilyName == "Report Variable"
        ? new Dictionary<string, float> { ["wght"] = 720 }
        : null
};
embedded.Add("Report Variable", File.ReadAllBytes("ReportVariable.ttf"));
```

`OfficeFontFaceCollection` accepts TrueType-glyf OpenType, WOFF 1, CFF/CFF2, and TrueType or CFF2 variable fonts. Managed single-face WOFF 2 decoding is available on every target. Extract and register individual faces from WOFF 2 font collections. The engine is part of `OfficeIMO.Core`; it does not require another font-program package or a license key.

For supported TrueType runs, the managed shaper uses the selected variation
coordinates when resolving glyphs and advances. Distinct instances of the same
source font keep distinct measurements. Extract a single face from a variable
TrueType font collection before selecting variation axes.

## What it provides


- `OfficeDocumentAccessMode`, `OfficeDocumentPersistenceMode`, `OfficeCreateOptions`, and `OfficeLoadOptions` for one lifecycle vocabulary across document packages.
- Dependency-free `IOfficeSecurityProvider`, CMS/X.509/XML-signature requests, options, findings, and results under the `OfficeIMO.Security` namespace. The same layer owns bounded OPC, VBA, and ODF/EPUB XML package-signature structure and atomic commit policy. The optional `OfficeIMO.Security` package supplies the concrete cryptographic provider.
- Dependency-free provenance inspection and selective removal contracts under `OfficeIMO.Provenance`, including exact C2PA carriers and IPTC AI-source declarations. Optional cryptographic verification is in `OfficeIMO.Security`.
- `OfficeColor` immutable RGBA values with named colors and hex parsing.
- `OfficeColorSpaceConverter` for dependency-free CMYK, CIE Lab/XYZ, calibrated gray, and calibrated RGB conversion to sRGB.
- `OfficeImageReader` and `OfficeImageInfo` for dependency-free image inspection where supported.
- `OfficeImageFit` for shared stretch, contain, and cover intent.
- `OfficeFontInfo`, `OfficeFontStyle`, `OfficeTextMeasurer`, and `OfficeTextMetrics` for deterministic layout estimates.
- `OfficeTrueTypeFont` and `OfficeFontFaceCollection` for first-party static and variable font measurement, glyph contours, and bounded renderer integration.
- `OfficeInkDocument`, `OfficeInkStroke`, sampled pressure/style metadata, recognition alternatives, and `OfficeInkRenderer` for reusable ink capture and projection.
- `OfficeMathExpression`, `OfficeMath`, MathML/LaTeX conversion, deterministic measurement, and `OfficeMathRenderer` for reusable structured equations.
- `OfficeShape`, `OfficeDrawing`, gradients, shadows, transforms, clipping, and vector descriptors that format-specific packages can map into their own coordinate systems.
- Linear and radial gradients support encoded sRGB and linear-light RGB interpolation. Use `gradient.WithColorInterpolation(OfficeGradientColorInterpolation.LinearRgb)` to create a detached linear-light gradient; `ColorInterpolation` reports its mode. Cloning, coordinate transforms, SVG import/export and raster output retain the mode. SVG `color-interpolation` inherits through CSS ancestors, including inline styles, independently of gradient template references.
- `OfficeConicGradient.CreateDrawing` expands clockwise stops into clipped vector regions for the shared raster, SVG and PDF routes. Color sampling uses premultiplied alpha. Narrow transitions can reuse the unused flat-region sampling budget; their final endpoint paint continues into an adjacent matching plateau when the budget permits, preventing repeated edge coverage from tinting that plateau. Wrap and near-center antialiasing remain approximations, with differences between PDF consumers.
- `OfficeRadialGradient.TransformCoordinates` preserves radial fields under affine rotation, shear and reflection. Its `CoordinateTransform` maps gradient coordinates into normalized shape coordinates; cloning and opacity changes retain that mapping. SVG import expands bounded radial repeat/reflect fields within the shared stop budget and retains other fields with `OfficeRadialGradient.WithSpreadMode(OfficeGradientSpreadMode.Repeat)` or `Reflect`. Cloning, transforms, raster sampling and SVG export preserve the spread mode. PDF export still requires finite expansion. Native boundary/exterior fields export as SVG 2 vector patterns with separate color and alpha composition. The shared SVG importer accepts shrinking-circle Pad, Repeat and Reflect fields, including point ends, and retains transparent regions outside ordinary SVG cones. Ordinary SVG point-focus boundary spreads retain their offset-weighted outside color and alpha; native XPS keeps its distinct endpoint rule. Pattern content retains its tile origin and stroke coverage offsets.
- `OfficeChartSnapshot` and chart rendering primitives shared by PDF and Office exporters.
- `OfficeRasterImage` and `OfficeDrawing.ToRasterImage(...)` for shared dependency-free raster rendering.
- `OfficeRasterImage.Load`, `Save` and `ToBytes` for bounded image decoding (PNG, JPEG, TIFF, WebP, GIF, BMP, icons and more) and encoding (PNG, JPEG, TIFF, WebP, AVIF, GIF, BMP, PBM, TGA and icons), with `OfficeRasterFrames` for every frame or page, animated GIF and WebP, multi-page TIFF and multi-resolution icons.
- Shared SVG formatting, primitive writing, image projection, text-block rendering, hatch-pattern, data-bar, and sparkline helpers.
- Drawing quality diagnostics for canvas bounds and text overlap checks.

Set `OfficeDrawingRasterRenderOptions.ThrowOnImageDecodeFailure` to `true` when every image must render. An unsupported image, failed optional codec, or decoded raster above `MaxRasterPixels` then stops rendering with `NotSupportedException`. Successful image decoding happens in the drawing pass, including nested groups and patterns.

High-quality image minification shares the operation's `MaxRasterPixels` budget with decoded images. The renderer charges its additional output buffer and floating-point sampling scratch before allocation. When that budget prevents an SVG safety comparison, structural findings remain available and the report identifies the unavailable visual inspection.

## Boundaries


- This package owns shared lifecycle contracts, persistence mechanics, drawing intent, ink/math models and renderers, raster buffers, SVG and raster encoding primitives, image projection, text layout helpers, chart drawing, and document-agnostic visual diagnostics.
- Security contracts live here so format packages can expose strongly typed opt-in APIs without depending on the optional cryptographic package. Core includes only the portable AES-CBC compatibility provider; CMS, XML DSig, certificate-chain, and private-key operations remain in `OfficeIMO.Security`.
- Word, Excel, PowerPoint, Visio, and PDF packages own source-document semantics: package parsing, layout policy, coordinate systems, style/theme resolution, and user-facing export APIs.
- Document packages should not add private ink or math ASTs, pixel engines, image encoders/decoders, SVG primitive writers, text wrapping engines, or duplicate image-transform loops when the behavior can reasonably live here.
- PDF keeps PDF-stream and page-writer behavior in `OfficeIMO.Pdf`; when it needs generic image-like drawing, vector descriptors, colors, chart snapshots, PNG helpers, or raster visual QA, it should use `OfficeIMO.Core` and the `OfficeIMO.Drawing` namespace.
- Unsupported or approximate source features belong in stable diagnostics from the adapter, not as silent omissions in a renderer.

## Dependency footprint


- **External:** None.
- **OfficeIMO:** This is the shared foundation; it does not depend on another OfficeIMO runtime package.

See the [complete OfficeIMO package map](../README.md) for related formats and conversion paths.

### Inspected caller raster decoding

`OfficeRasterDecodeOptions.ImageCodec` supplies a trusted decoder for inspected
payloads outside the managed subset. The shared boundary validates resource limits,
frame selection and returned dimensions, preserves input bytes, and observes
cancellation before and after the callback. WebP decoding failures, still or animated,
do not fall through to a caller codec. Drawing exports retain caller provenance and distinguish
visible failure placeholders from decoded source pixels.

### Bounded AVIF still images

AVIF decoding accepts bounded still pictures, stored whole or as a grid of tiles, with 8, 10 or 12 bits per sample: YUV 4:2:0, 4:2:2 and 4:4:4 color, RGB (4:4:4 with the identity matrix) and monochrome grayscale, with reduced or full still-picture headers and optional same-depth full-range monochrome alpha. Full headers use one unlayered operating point, no timing/decoder model, and one shown key frame. Primary grayscale items may use full or limited range; an auxiliary alpha plane must use full range. It produces eight-bit straight-alpha RGBA using the declared CICP range and matrix; PDF 1.5 and later output keeps the ten- and twelve-bit samples as 16-bit images. Pictures with an ICC profile are converted to sRGB from it, and otherwise Display P3 and BT.2020 pictures from their code points. A profile that cannot be applied is reported. PQ and HLG pictures are tone-mapped to sRGB with the curve of Report ITU-R BT.2408, Annex 5: reference white (203 cd/m²) becomes sRGB white, brighter highlights are rolled off, and conversions that write a report list the picture as approximated. Other SDR pictures keep their samples. Crop, rotation and mirroring stored in the file are applied, so the image has the size and direction in which it is shown; an Exif orientation in the file is ignored, because AVIF stores the direction in these properties. Depth and gain maps are ignored too. Film grain described in the file is added to the picture. Image sequences and layered pictures are outside this decoder contract. The original encoded buffer, reconstruction planes and final pixels share the retained-memory limit; cancellation and work limits apply through reconstruction and composition. Malformed selected items and limit failures cannot invoke a caller codec. A validated item with an unsupported color matrix or vertical/colocated chroma placement goes to the `ImageCodec` of the request or, without one, to the codec registered in `OfficeRasterImageCodecs.Platform`; managed 4:2:0 composition currently qualifies centered/unspecified chroma placement, and 4:2:2 chroma is centered between its two pixels. Reconstruction needs about six bytes of the 256 MiB retained-memory limit for each coded sample, so a 12-megapixel 4:4:4 photo fits.
