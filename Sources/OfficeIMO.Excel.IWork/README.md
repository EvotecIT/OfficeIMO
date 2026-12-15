# OfficeIMO.Excel.IWork

`OfficeIMO.Excel.IWork` is the opt-in adapter for importing modern Apple Numbers files into editable `OfficeIMO.Excel` workbooks. Installing `OfficeIMO.Excel` alone does not add the iWork reader.

```bash
dotnet add package OfficeIMO.Excel.IWork
```

```csharp
using OfficeIMO.Excel.IWork;
using OfficeIMO.IWork;

IWorkSourceDocument source = IWorkSourceDocument.Load("source.numbers");
IWorkConversionReport? report = null;
using ExcelDocument converted = source.ToExcel(new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    OnReport = finished => report = (IWorkConversionReport)finished
});

Console.WriteLine(report!.ProjectionKind);
Console.WriteLine(report.HasLoss);
converted.Save("converted.xlsx");
```

`IWorkSourceDocument.Load` reads and bounds the source independently of destination policy. `ToExcel(options)` returns the workbook and hands its `IWorkConversionReport` (diagnostics, preserved source records and whether the output is editable or a visual fallback) to `OnReport`; `ToExcelAsync` returns both in an `OfficeConversionResult`. Partial reconstructions are returned and reported, and `report.ThrowIfLoss()` or `report.RequireCompleteEditableReconstruction()` rejects them. The typed Numbers projection comes from `source.ReadNumbers()`. `SaveAsExcel` writes the workbook and returns the report, and `LossPolicy = OfficeLossPolicy.Fail` in its options rejects reported loss.

The same options control loss and output. `LossPolicy = OfficeLossPolicy.Fail` rejects a conversion that reports loss, `FileConflict = OfficeFileConflictPolicy.Fail` keeps an existing file, and `MaxOutputBytes` (1 GiB by default) limits the saved file.

A qualified 2D column chart keeps its series names, categories and values linked to real worksheet cells. `IWorkNumbersSheet.Charts` exposes the original table binding and chart frame. Excel styling and placement beside the source grid are reported as approximations. [Chart support and native evidence](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#numbers-linked-column-charts)

Supported formula functions use qualified native identifiers and argument counts; see the [function subset](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#formula-functions). Nested `OR`, `POWER`, qualified `TEXTJOIN`, `MINA`, `MAXA`, `AVERAGEA`, `OFFSET`, `PROB` and `RANDBETWEEN` retain editable expressions and typed caches. Native Numbers 14.5 exports qualify `OFFSET`, `PROB` and `RANDBETWEEN`. `GCD` and `LCM` calls retain numeric literals and bounded scalar-numeric references within the [qualified fifteen-digit operand and exact LCM result bounds](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#formula-functions), including `GCD(B2,C2,D2)` and `LCM($B$2,$C$2:$D$2,1)`. Blank/mixed-type, formula-dependent, whole-axis, coercion and larger-operand cases retain caches with incomplete-expression diagnostics. Local recalculation supports bounded rectangular `OFFSET` range arguments and single-cell results, finite numeric `PROB` vectors, and nonempty integer intersections of finite `RANDBETWEEN` bounds through ±(2^53−1), including qualified fractional bounds. Empty integer intervals retain their source caches because native Numbers and Excel produce different results for these cases. See the shared [Excel calculation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.excel-guide.md#formula-inspection-and-calculation-policy) for limits.

`MINA`, `MAXA` and `AVERAGEA` identities and argument counts are independently checked. Their saved/reopened formulas, numeric caches and local recalculation use synthetic native-format inputs; Apple-produced document, export and argument-type equivalence qualification remain open. Apple disallows direct text arguments to `MAXA`, while local Excel recalculation treats them as zero. `TEXTJOIN` uses `_xlfn.TEXTJOIN` in XLSX; source expressions retain the native function name and semantic table labels. Unsupported or ambiguous expressions retain valid caches without an editable formula; inspect `FormulaIsComplete` and `IWORK_TABLE_FORMULA_PARTIAL`. Cached values do not establish recalculation or cache freshness.

`NOT`, `TRUE`, `EXACT`, `LOWER`, `TRIM` and `UPPER` retain editable expressions with typed Boolean/text caches. Native `NOT` and `UPPER` cases qualify saved/reopened XLSX and recalculation after literal edits; source decoding independently qualifies `EXACT`, `LOWER` and `TRIM`. Synthetic `TRUE()` input demonstrates that conversion preserves a stale Boolean cache until explicit recalculation. ASCII casing and ordinary-space cleanup are covered; locale/Unicode behavior and Apple export equivalence remain unqualified.

Qualified base user-hidden rows and columns remain hidden in XLSX, while their values, formulas and styles remain editable. `source.ReadNumbers()` retains the table’s `HiddenRows` and `HiddenColumns` as sorted one-based positions. Other hidden/filter/group states require the existing partial policy and retain source diagnostics; see the [visibility contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md).

Individual row heights and column widths are carried into XLSX. Heights remain in points; widths use Excel character units. Out-of-range dimensions are rejected before destination creation.

Supported selected, region and alternating body-row solid fills become XLSX backgrounds, including styled and unstored empty cells. Selected fills override region defaults; region styling obeys the bounded destination style budget. Explicit no-fill keeps the reconstructed cell unfilled. Values and formula caches retain their types; unsupported fills and banding declarations remain diagnosed on the source projection.

Supported modern number, percentage, currency, and scientific formats keep numeric values and formula caches numeric. XLSX retains explicit decimal places, digit grouping, and minus, red, or parenthesized negative styles. Scientific cells use a single-digit mantissa and `E+00` exponent with zero-to-thirty fractional places. Nondefault scientific negative styles and grouping remain unqualified. Numbers' automatic decimal mode maps to fifteen optional fractional places (mantissa places for scientific cells) and emits `IWORK_NUMBERS_AUTOMATIC_DECIMALS_APPROXIMATED`; significant-digit selection and scientific notation can differ. Currency cells use their source three-letter identifier as a visible prefix, such as `USD -1,234.50`. Accounting negatives retain parentheses. `IWORK_NUMBERS_CURRENCY_DISPLAY_APPROXIMATED` reports that currency symbols, locale-specific placement, and accounting alignment are not reconstructed. Custom and other format families remain outside this subset. Unsupported selected formats emit `IWORK_TABLE_NUMBER_FORMAT_UNSUPPORTED` and require the partial-reconstruction policy to retain raw editable values.

Fixed abbreviated durations retain the qualified unit range: hour/minute → `[h]"h" m"m"`, hour/second → `[h]"h" m"m" s"s"`, minute/second → `[m]"m" s"s"`, and second-only → `[s]"s"`. Values and typed formula caches stay numeric after source seconds are converted to day serials; formulas remain editable and recalculate after operand changes. Fixed day-only durations use `0"d"` over numeric day serials.

Fixed hour/millisecond, minute/millisecond and second/millisecond ranges use `[h]"h" m"m" s.000"s" `, `[m]"m" s.000"s" ` and `[s].000"s" ` respectively, preserving the native XLSX codes and terminal space. The [Numbers 14.5 millisecond reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/numbers-duration-milliseconds-v14.5.json) checks 42 typed caches, 21 formulas and post-edit recalculation. Numbers displays separate millisecond labels; destination fractional-second display is an explicit approximation. Native Excel appearance remains unqualified for this reference.

`IWORK_NUMBERS_DURATION_DISPLAY_APPROXIMATED` reports unit spacing, fractional rounding and negative-display limits. The [Numbers 14.5 second-range reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/numbers-duration-seconds-v14.5.json) retains 42 cells, 21 formulas and native XLSX codes/caches. Integral shared display matches its native PDF, while fractional seconds and native Excel rendering differ. Excel shows hashes for the recorded negative hour/second and minute/second cells. Whole days preserve their display; fractional days use numeric rounding rather than source truncation. Other duration styles, unit ranges, millisecond-only totals, automatic units and locale retain source warnings and require the partial policy.

Qualified complete date/time patterns preserve editable typed dates, original formula caches and selected XLSX format codes. For example, `dd/MM/y HH:mm` becomes `dd/mm/yyyy hh:mm`; `h:mm a` becomes `h:mm am/pm`. The [source contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#conversion-acceptance-and-fidelity) lists all five patterns. `IWORK_NUMBERS_DATE_DISPLAY_APPROXIMATED` reports locale and calendar limits. Pre-1900 dates and values whose precision cannot survive XLSX still require visual fallback; the partial policy does not bypass these guards.

Fraction selections retain one-, two-, or three-digit denominator precision, or fixed denominators 2, 4, 8, 16, 10, and 100. XLSX uses mixed fractions with explicit minus and zero sections, such as `# ?/8;-# ?/8;0`; proper fractions have no leading zero and zero remains visible. `IWORK_NUMBERS_FRACTION_DISPLAY_APPROXIMATED` reports midpoint-rounding, equivalent-fraction normalization, and spacing differences. Values and formula caches remain numeric. Fraction precision is separate from automatic decimal formatting, so a fraction alone does not produce the automatic-decimal diagnostic. Nondefault fraction negative styles, grouping, and other controls remain unsupported.

Choose the acceptance policy explicitly when source details cannot be represented:

```csharp
var options = new IWorkConversionOptions {
    Mode = IWorkConversionMode.Auto,
    KeepPartialEditableContent = true,
    RequireCompleteVisualCoverage = true
};
```

This retains bounded recoverable editable content and reports incomplete details. If editable output cannot be produced, it rejects a first-page or composite preview. `KeepPartialEditableContent` defaults to `false`; `RequireCompleteVisualCoverage` defaults to `true`. To accept an incomplete preview, set `RequireCompleteVisualCoverage = false` and inspect the coverage and fidelity report delivered to `OnReport`. `ToExcel` can return permitted partial or preview output, so keep that report when using it. `report.RequireCompleteEditableReconstruction()` checks assessed content completeness; it does not establish identical appearance or field-level fidelity. `Report.ThrowIfLoss()` also rejects unassessed record fidelity. These policies do not bypass source limits or destination safety checks.

Table-region defaults and selected text styles preserve fonts, emphasis, foreground colors and horizontal alignment in XLSX without changing numeric values or formula caches. Unsupported paragraph layout, highlights and transparency produce `IWORK_NUMBERS_TABLE_TEXT_STYLE_PARTIAL`. Applying defaults to empty cells is bounded to 100,000 cells per table and 1,000,000 per conversion; source tables remain sparse.

Complete text-valued formula results retain a uniform font, emphasis, opaque foreground color, horizontal alignment and whole-cell hyperlink without replacing the expression or cached value. A formula cache with several runs is supported when their effective formatting agrees. Mixed result fonts or hyperlinks, incomplete source text or formatting and unsupported paragraph layout produce `IWORK_NUMBERS_EXCEL_RICH_TEXT_PARTIAL` and require explicit partial acceptance. XLSX formula caches cannot hold rich-text spans. The [Numbers reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/numbers-formula-formatting-v14.5.json) checks two independently styled formula results against Apple's saved XLSX.

Selected and applicable body/header/footer region top/middle/bottom cell alignment becomes XLSX vertical alignment, including unstored empty positions. `IWorkTable.GetPadding` and `GetVerticalAlignment` expose effective layouts without materializing source cells. XLSX has no four-sided cell padding setting. Explicit zero, uniform four-point and Apple’s 2/0/2/2-point insets are reported as `IWORK_NUMBERS_CELL_PADDING_APPROXIMATED` in left/top/right/bottom order. Other insets produce `IWORK_NUMBERS_CELL_PADDING_OMITTED` and require `KeepPartialEditableContent = true`, as do unsupported rich text and table paragraph styles. The Numbers PDF workflow carries effective insets into its worksheet canvas. Otherwise automatic conversion uses an available permitted preview, and `EditableOnly` rejects the omission. Partial output fails `Report.RequireCompleteEditableReconstruction()`.

Set `NormalizeWorksheetNames = true` to use the Excel owner's rules for invalid, long, or colliding worksheet names. The report's `WorksheetMappings` links each destination name to its one-based source sheet/table position and original name. Each source table still receives its own worksheet; table-local formulas retain their references. Renames produce `IWORK_NUMBERS_WORKSHEET_RENAMED`, an approximation diagnostic. Coordinate-backed single-cell, same-target endpoint ranges and finite rectangular cross-table references bind native table identities to the actual destination worksheet names, including forward references and normalized collision suffixes. Mixed absolute and relative endpoints retain their flags. Table-local and cross-table whole-row/column and header-named axis references map to explicit ranges over the current target table body: header columns are excluded from row references, and header/footer rows are excluded from column references. `IWORK_NUMBERS_TABLE_BODY_RANGE_APPROXIMATED` reports fixed extents and lost native named labels or automatic table expansion; `ThrowIfLoss()` rejects it. Other named-reference families remain unqualified. Single cells retain mixed flags and do not introduce the fixed-body approximation; endpoint ranges use one qualifier and require the same target identity. Unresolved identities and ambiguous table-body metadata can leave a recovered cache without a translatable formula. The resulting formula omission requires explicit partial acceptance before the adapter can publish that cache as a constant.

```csharp
IWorkConversionReport? normalizedReport = null;
using ExcelDocument normalized = source.ToExcel(new IWorkConversionOptions {
    NormalizeWorksheetNames = true,
    OnReport = finished => normalizedReport = (IWorkConversionReport)finished
});
foreach (NumbersWorksheetMapping mapping in normalizedReport!.WorksheetMappings) {
    Console.WriteLine($"{mapping.SourceSheetIndex}/{mapping.SourceTableIndex}: {mapping.RequestedName} -> {mapping.DestinationName}");
}
```

Loading and converting both accept cancellation:

```csharp
using var cancellation = new CancellationTokenSource();
IWorkSourceDocument cancellableSource = IWorkSourceDocument.Load(
    "source.numbers", new IWorkLoadOptions { ExpectedKind = IWorkDocumentKind.Numbers }, cancellation.Token);
using ExcelDocument cancellable = cancellableSource.ToExcel(options, cancellation.Token);
```

The token supplied when opening a package applies to later projections and conversions by default. Pass a cancellable token to an adapter to replace it for that operation, or use `WithCancellation` for a reusable source view. Direct path saves protect packages opened by path or through an identifiable file stream. Give a byte-array or memory-stream source a separate destination.

The adapter directly depends on `OfficeIMO.Core`, `OfficeIMO.IWork`, and `OfficeIMO.Excel`. It does not add iWork support to the default Excel package graph.

XLSX has no equivalent for font-relative character tracking. Nonzero tracking in selected table or rich-text styles requires partial acceptance and remains on the source projection.

See the [iWork support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md) for supported structures and conversion limits.

Qualified Numbers root cell comments retain plain text, display author, UTC creation time and cell address as XLSX threaded comments. Inspect `IWorkTableCell.Comment` on the source projection. Replies and unsupported comment records remain diagnosed; author normalization and empty comment text use destination fallback. See the [table-comment contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md#table-cell-comments).

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Excel.IWork` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
