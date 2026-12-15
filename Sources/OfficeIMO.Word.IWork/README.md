# OfficeIMO.Word.IWork

`OfficeIMO.Word.IWork` is the opt-in adapter for importing modern Apple Pages files into editable `OfficeIMO.Word` documents. Installing `OfficeIMO.Word` alone does not add the iWork reader.

```bash
dotnet add package OfficeIMO.Word.IWork
```

```csharp
using OfficeIMO.IWork;
using OfficeIMO.Word.IWork;

IWorkSourceDocument source = IWorkSourceDocument.Load("source.pages");
IWorkConversionReport? report = null;
using WordDocument converted = source.ToWord(new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    OnReport = finished => report = (IWorkConversionReport)finished
});

Console.WriteLine(report!.ProjectionKind);
Console.WriteLine(report.HasLoss);
converted.Save("converted.docx");
```

`IWorkSourceDocument.Load` reads and bounds the source independently of destination policy. `ToWord(options)` returns the document and hands its `IWorkConversionReport` (diagnostics, preserved source records and whether the output is editable or a visual fallback) to `OnReport`; `ToWordAsync` returns both in an `OfficeConversionResult`. Partial reconstructions are returned and reported, and `report.ThrowIfLoss()` or `report.RequireCompleteEditableReconstruction()` rejects them. The typed Pages projection comes from `source.ReadPages()`. `SaveAsWord` writes the document and returns the report, and `LossPolicy = OfficeLossPolicy.Fail` in its options rejects reported loss.

The same options control loss and output. `LossPolicy = OfficeLossPolicy.Fail` rejects a conversion that reports loss, `FileConflict = OfficeFileConflictPolicy.Fail` keeps an existing file, and `MaxOutputBytes` (1 GiB by default) limits the saved file.

Qualified body image attachments retain their inline run positions and point-sized frames. Native-saved cached flow positions do not become floating DOCX offsets or require measurement rounding. The [Pages image reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-created-images-v15.4.json) covers PNG alpha, JPEG, descriptions and a native resize through strict save/reopen. Floating image and preview frames also convert source points to Word’s pixel API. A qualified table attachment occupies its own paragraph and becomes a Word table between the surrounding body paragraphs. The adapter removes an empty, neutral attachment paragraph when no floating object needs it as a page anchor. Consecutive tables retain a paragraph separator so receiving applications keep them distinct. Meaningful paragraph spacing, indentation, alignment and pagination flags retain their host paragraph. Nonzero placement modes, tables mixed with other paragraph content, repeated attachment positions for one drawable, and attachment-run hyperlinks remain unsupported. Other source or destination limits can still require the explicit partial policy.

An unmerged inline table with explicit fixed row sizing, complete row/column dimensions, zero offset/rotation and a matching frame can retain complete editable acceptance. Its fixed DOCX grid uses the source widths, and the frame must fit the recovered page content area. The [native table-flow reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-inline-table-flow-word-v16.113.3.json) qualifies the controlled Pages border table through strict DOCX and complete PDF conversion. Word 16.113.3 and OfficeIMO PDF preserve its 432-by-127-point frame within the recorded raster tolerance. Pages 15.4 reimports the same DOCX at 150 points high; that receiving-application row-sizing difference and font substitutions remain appearance limits.

Individual table row heights and column widths are carried into DOCX in twips under the adapter’s precision policy. A resolved native automatic-resize setting maps row heights to minimum constraints, allowing wrapped cell text to grow the row. Unresolved or malformed settings are diagnosed.

Fixed rows, including an absent automatic-resize setting, preserve their physical height in Word by accounting for its added bottom cell padding. A 32-point row with four-point bottom padding uses a 28-point DOCX exact-height declaration. The largest active bottom inset controls each row, including vertical merge continuations; removed horizontal continuations do not contribute. Word row-height declarations are limited to 31,680 twips, and exact declarations must remain positive after padding. An incompatible row box rejects editable reconstruction even under the partial policy. Automatic rows retain their separate minimum-height contract.

Table-region defaults and selected text styles preserve supported fonts, emphasis, colors, alignment, indents, spacing and pagination flags in DOCX. Explicit rich-text formatting takes precedence. Source font sizes and paragraph measurements must fit Word’s destination range; the partial policy permits rounding with the precision diagnostic.

Selected single-line Pages header and footer fields with known page margins keep their left, center and right positions through editable Word tabs. The [Pages 16.0 reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-positioned-running-stories-v16.json) qualifies saved tab positions and PDF horizontal placement. Independent field wrapping is reported as an approximation. Unsupported positioned fields still require partial editable acceptance.

Paragraph text formatting also applies to the paragraph mark, so empty paragraphs retain their declared font metrics. The [native Pages reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-simple-v15.4.json) qualifies a complete three-paragraph body, including an empty paragraph, against Apple DOCX and PDF exports. Saved OfficeIMO DOCX rendering in Pages matches this fixture's word positions; broader pagination and typography remain unqualified.

Selected native padding becomes Word cell margins, and top/middle/bottom alignment becomes Word vertical alignment. Source points must fit the Word cell-margin range; the partial policy permits twip rounding with a precision diagnostic. Supported selected and unbanded region solid fills become DOCX shading. Explicit no-fill overrides clear inherited fills, including on empty cells. Unsupported fills and banding retain source diagnostics and follow the conversion acceptance policy.

Supported numeric table formats become editable DOCX text: decimal precision, grouping, percentages, scientific notation, fractions, currency-code prefixes and negative-value parentheses. Red negative formats become run color. The report identifies display approximation because locale-specific symbols, automatic precision and source appearance can differ. Qualified date/time patterns and fixed abbreviated day-only, hour/minute, hour/second, minute/second or second-only durations also become editable table text through the shared numeric, calendar and elapsed formatters; see the [five-pattern source contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#conversion-acceptance-and-fidelity). Raw values and formula caches remain on the source projection; formatting does not change its raw display properties. Native Pages export qualification remains outside this bounded contract.

Qualified source-hidden table rows and columns remain visible in editable DOCX output. Conversion requires `KeepPartialEditableContent = true` and reports `IWORK_PAGES_TABLE_VISIBILITY_OMITTED`; strict conversion uses visual fallback when available. Hidden positions and cell content remain on the typed source projection.

Qualified root table comments become DOCX comments anchored to the cell's direct paragraphs, including otherwise empty cells. Plain text, display author and UTC creation time are preserved through the Word comment owner. Replies and collaboration state remain unsupported. Comment text or author names that would require normalization use destination fallback; other source and layout limits still follow the chosen conversion policy. Native Pages export and rendered comment appearance are not qualified.

Choose the acceptance policy explicitly when source details cannot be represented:

```csharp
var options = new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    KeepPartialEditableContent = true,
    RequireCompleteVisualCoverage = true
};
```

This retains bounded recoverable editable content and reports incomplete details. If editable output cannot be produced, it rejects a first-page or composite preview. `KeepPartialEditableContent` defaults to `false`; `RequireCompleteVisualCoverage` defaults to `true`. To accept an incomplete preview, set `RequireCompleteVisualCoverage = false` and inspect the coverage and fidelity report delivered to `OnReport`. `ToWord` can return permitted partial or preview output, so keep that report when using it. `report.RequireCompleteEditableReconstruction()` checks assessed content completeness; it does not establish identical appearance or field-level fidelity. `Report.ThrowIfLoss()` also rejects unassessed record fidelity. These policies do not bypass source limits or destination safety checks.

Table geometry outside the qualified inline profile requires the partial policy and becomes a flowing editable Word table. `IWORK_PAGES_TABLE_LAYOUT_APPROXIMATED` identifies that approximation. Ordinary page dimensions and margins can be rounded to DOCX units without the partial policy when the rounded layout remains valid. `IWORK_PAGES_DOCX_PRECISION` reports the approximation. Other geometry retains its existing precision rules. Non-left running text fields, inherited section stories, and unsupported text-box frame layout require partial acceptance when their native layout cannot be represented.

Qualified decimal levels 0 and 1 retain starts, restarts, parent resets and continuation through ordinary text. The adapter seeds a new DOCX numbering instance with the recovered counter when a source restart, text gap or parent transition requires it. Instance starts apply once; a child level retains its default reset to one. Parent transitions use a fresh scope so receiving applications cannot carry a prior child restart into the next sequence. `IWorkTextParagraph.ListLayout` retains marker geometry. The bounded decimal profile maps marker indentation, text offset and hanging indentation into paragraph and numbering-level properties, with whole-point marker size independent of uniform body-run size. Half-point marker values retain their precision through `OfficeLength`. The [half-point reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-halfpoint-lists-v15.4.json) covers one Pages 15.4 open/save/reopen cohort whose receiving-DOCX export matches the native PDF; other applications and font environments retain separate gates. A marker-font change starts a new numbering instance so it cannot alter earlier markers. Other marker geometry requires `KeepPartialEditableContent = true` and reports `IWORK_PAGES_LIST_LAYOUT_APPROXIMATED`.

The [Pages continuation reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-list-continuation-v15.4.json) checks root/nested left indents of 330/690 twips, a 330-twip hanging indent, 11-point Calibri marker declarations and 12-point Arial body text. Pages 15.4 reopens the DOCX without repair or font warnings and preserves all counters and text/marker starts. It renders the declared 11-point markers at 12 points; exact native marker-size rendering remains unqualified. The earlier [paragraph/list reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-paragraph-list-v15.4.json) retains its separate 393-twip unscaled-marker qualification.

The [counter component references](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/list-counter-mapping-v15.4.json) check child restart at five followed by a parent reset, continuation through ordinary text, and continuation after a marker-font change. Pages 15.4 retains every counter and paragraph in the saved DOCX cases. These synthetic partial-conversion cases qualify counter acceptance only.

Loading and converting both accept cancellation:

```csharp
using var cancellation = new CancellationTokenSource();
IWorkSourceDocument cancellableSource = IWorkSourceDocument.Load(
    "source.pages", new IWorkLoadOptions { ExpectedKind = IWorkDocumentKind.Pages }, cancellation.Token);
using WordDocument cancellable = cancellableSource.ToWord(options, cancellation.Token);
```

The token supplied when opening a package applies to later projections and conversions by default. Pass a cancellable token to an adapter to replace it for that operation, or use `WithCancellation` for a reusable source view. Direct path saves protect packages opened by path or through an identifiable file stream. Give a byte-array or memory-stream source a separate destination.

The adapter directly depends on `OfficeIMO.Core`, `OfficeIMO.IWork`, and `OfficeIMO.Word`. It does not add iWork support to the default Word package graph.

Font-relative character tracking is mapped to Word run spacing when the effective font size is known. Signed-twip quantization is reported; unknown font size and destination range violations remain unsupported.

See the [iWork support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md) for supported structures and conversion limits.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Word.IWork` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
