# OfficeIMO.PowerPoint.IWork

`OfficeIMO.PowerPoint.IWork` is the opt-in adapter for importing modern Apple Keynote files into editable `OfficeIMO.PowerPoint` presentations. Installing `OfficeIMO.PowerPoint` alone does not add the iWork reader.

```bash
dotnet add package OfficeIMO.PowerPoint.IWork
```

```csharp
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint.IWork;

IWorkSourceDocument source = IWorkSourceDocument.Load("source.key");
IWorkConversionReport? report = null;
using PowerPointDocument converted = source.ToPowerPoint(new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    OnReport = finished => report = (IWorkConversionReport)finished
});

Console.WriteLine(report!.ProjectionKind);
Console.WriteLine(report.HasLoss);
converted.Save("converted.pptx");
```

`IWorkSourceDocument.Load` reads and bounds the source independently of destination policy. `ToPowerPoint(options)` returns the presentation and hands its `IWorkConversionReport` (diagnostics, preserved source records and whether the output is editable or a visual fallback) to `OnReport`; `ToPowerPointAsync` returns both in an `OfficeConversionResult`. Partial reconstructions are returned and reported, and `report.ThrowIfLoss()` or `report.RequireCompleteEditableReconstruction()` rejects them. The typed Keynote projection comes from `source.ReadKeynote()`. `SaveAsPowerPoint` writes the presentation and returns the report, and `LossPolicy = OfficeLossPolicy.Fail` in its options rejects reported loss.

The same options control loss and output. `LossPolicy = OfficeLossPolicy.Fail` rejects a conversion that reports loss, `FileConflict = OfficeFileConflictPolicy.Fail` keeps an existing file, and `MaxOutputBytes` (1 GiB by default) limits the saved file.

Qualified opaque slide background colors and explicit no-fill overrides survive PPTX save/reopen, including selected style inheritance. Unsupported backgrounds require visual fallback or explicit partial conversion and retain source diagnostics. See the [background contract and native evidence](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#keynote-slide-backgrounds) for the supported color subset and remaining master/export limits.

Qualified fixed images and text from the selected Keynote layout become editable objects behind slide-local content in PPTX. This preserves static branding under Keynote’s default layering. Active layout content outside the supported profile retains omission diagnostics. [Slide layout support and native evidence](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#keynote-selected-slide-layouts)

Selected text frames preserve recovered placeholder geometry, inherited margins, vertical alignment and shrink-to-fit. Qualified character lists preserve marker placement and relative size with a uniform known text font size. Interacting paragraph indents, mixed font sizes and marker scales outside whole percentages from 25% to 400% remain unsupported. The [strict everyday subset](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#qualified-everyday-subset) records native source/export and rendered evidence for a two-slide deck, including presenter notes and a wrapped fixed-frame probe.

Native `?slideid=<UUID>` targets resolve through selected slide-node identities in package metadata, and `?slide=next` resolves to the next source position. The adapter writes stable PPTX slide links while the source projection retains the original values. Missing or ambiguous identities and a missing next slide remain unsupported, including under the partial policy. Finite text-frame insets round to the PPTX EMU grid with `IWORK_KEYNOTE_PPTX_PRECISION` evidence; out-of-range values remain rejected. The [three-slide native reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/keynote-slide-links-v15.4.json) qualifies default editable conversion, save/reopen and full-slide PDF link targets for Keynote 15.4.

Table-region defaults and selected text styles preserve supported fonts, emphasis, colors and paragraph alignment in PPTX, including empty cells. Explicit rich-text formatting takes precedence. Table paragraph pagination flags require the partial policy and produce `IWORK_KEYNOTE_PARAGRAPH_PAGINATION_OMITTED`; strict conversion uses visual fallback.

Selected native cell padding becomes PowerPoint table-cell margins, and top/middle/bottom alignment becomes the cell anchor. Values must fit the PPTX margin range; the partial policy permits EMU rounding with a precision diagnostic.

Supported selected and unbanded region fills override the PPTX table theme, including explicit no-fill and unstored empty cells. Selected fills take precedence over region defaults. Unsupported fills and banding remain diagnosed on the source projection; banding and complete native appearance remain unqualified.

Individual table row heights and column widths are carried into PPTX. If their total differs from the table’s drawable extent, the adapter scales them proportionally and reports `IWORK_KEYNOTE_TABLE_SIZING_SCALED` as an approximation. Measurements are quantized to EMUs with a separate precision diagnostic.

Supported numeric table formats become editable PPTX text: decimal precision, grouping, percentages, scientific notation, fractions, currency-code prefixes and negative-value parentheses. Red negative formats become run color. The report identifies display approximation because locale-specific symbols, automatic precision and source appearance can differ. Qualified date/time patterns and fixed abbreviated day-only, hour/minute, hour/second, minute/second or second-only durations also become editable table text through the shared numeric, calendar and elapsed formatters; see the [five-pattern source contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#conversion-acceptance-and-fidelity). Raw values and formula caches remain on the source projection; formatting does not change its raw display properties. Native Keynote export qualification remains outside this bounded contract.

Qualified source-hidden table rows and columns remain visible in editable PPTX output. Conversion requires `KeepPartialEditableContent = true` and reports `IWORK_KEYNOTE_TABLE_VISIBILITY_OMITTED`; strict conversion uses visual fallback when available. Hidden positions and cell content remain on the typed source projection.

Choose the acceptance policy explicitly when source details cannot be represented:

```csharp
var options = new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    KeepPartialEditableContent = true,
    RequireCompleteVisualCoverage = true
};
```

This retains bounded recoverable editable content and reports incomplete details. If editable output cannot be produced, it rejects a first-page or composite preview. `KeepPartialEditableContent` defaults to `false`; `RequireCompleteVisualCoverage` defaults to `true`. To accept an incomplete preview, set `RequireCompleteVisualCoverage = false` and inspect the coverage and fidelity report delivered to `OnReport`. `ToPowerPoint` can return permitted partial or preview output, so keep that report when using it. `report.RequireCompleteEditableReconstruction()` checks assessed content completeness; it does not establish identical appearance or field-level fidelity. `Report.ThrowIfLoss()` also rejects unassessed record fidelity. These policies do not bypass source limits or destination safety checks.

Qualified non-tiered decimal levels 0 and 1 retain starts, restarts and parent resets. Resuming after ordinary text, returning to a parent level or changing the qualified marker font/size restates the recovered counter for the receiving application. Counters outside 1–32767 are rejected before destination mutation. The bounded decimal marker profile stores a whole-point marker size independently of uniform body-run size through `BulletSize`, preserving 11-point marker declarations with 12-point text without percentage rounding. Other marker profiles keep their existing measurement and fidelity checks; native Keynote rendering retains its own qualification boundary.

The [counter component references](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/list-counter-mapping-v15.4.json) retain every counter and paragraph after Keynote 15.4 imports the saved PPTX and exports PDF. They cover a child restart followed by a parent reset, continuation through ordinary text and a marker-font change. The synthetic partial-conversion cases use a resized table frame to expose all paragraphs. The explicit-restart case displays a missing-font warning; full layout and font appearance remain unqualified. Composed table PDFs retain the markers and report their inline layout approximation.

The Keynote 16.0 Basic White auto-height boxes retain their width and vertical center. The adapter measures a destination text frame and reports `IWORK_KEYNOTE_AUTO_HEIGHT_APPROXIMATED`. Saved rotation for photographs and text boxes matches Apple’s PPTX export in the [Keynote 16.0 rotation reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/keynote-rotation-v16.0.json). Keep-lines is inactive in qualified unlinked, horizontal, single-column fixed frames. Keep-with-next, page breaks, unknown frame layouts, linked flows, presenter notes and table-cell pagination retain the strict checks. Under the partial policy, recovered slides remain editable when those paragraph flags cannot be represented; the report retains the pagination diagnostic and partial-reconstruction finding.

Loading and converting both accept cancellation:

```csharp
using var cancellation = new CancellationTokenSource();
IWorkSourceDocument cancellableSource = IWorkSourceDocument.Load(
    "source.key", new IWorkLoadOptions { ExpectedKind = IWorkDocumentKind.Keynote }, cancellation.Token);
using PowerPointDocument cancellable = cancellableSource.ToPowerPoint(options, cancellation.Token);
```

The token supplied when opening a package applies to later projections and conversions by default. Pass a cancellable token to an adapter to replace it for that operation, or use `WithCancellation` for a reusable source view. Direct path saves protect packages opened by path or through an identifiable file stream. Give a byte-array or memory-stream source a separate destination.

The adapter directly depends on `OfficeIMO.Core`, `OfficeIMO.IWork`, and `OfficeIMO.PowerPoint`. It does not add iWork support to the default PowerPoint package graph.

Fully contained rectangular masks on qualified untransformed Keynote pictures become editable PowerPoint crops. The saved frame and cropped picture remain available in the composed PDF. Curved masks and effects retain omission diagnostics. See the [Keynote 16.0 crop reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/keynote-rectangle-mask-v16.0.json).

Font-relative character tracking is mapped to `PowerPointTextRun.CharacterSpacing` when the effective font size is known. PPTX stores hundredths of a point and reports quantization. The qualified image deck now uses the default editable path; shared PDF/image rendering reports its current spacing approximation.

See the [iWork support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md) for supported structures and conversion limits.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.PowerPoint.IWork` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
