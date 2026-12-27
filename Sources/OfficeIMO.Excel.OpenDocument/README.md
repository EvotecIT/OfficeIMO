# OfficeIMO.Excel.OpenDocument

`OfficeIMO.Excel.OpenDocument` explicitly converts between `OfficeIMO.Excel` workbooks and native `OfficeIMO.OpenDocument` spreadsheets. It does not invoke Excel or LibreOffice; the adapter depends on the two OfficeIMO object-model packages it connects.

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;

using ExcelDocument workbook = ExcelDocument.Load("report.xlsx");
OfficeConversionReport report = null!;
using OdsDocument converted = workbook.ToOds(new() { OnReport = r => report = r });
converted.Save("report.ods");

foreach (var mapping in ((OdfConversionReport)report).Mappings) {
    Console.WriteLine($"{mapping.Feature}: {mapping.Status} ({mapping.Count})");
}
```

The adapter maps worksheets, typed cell values, formulas, hyperlinks, comments and ODF annotations, merges, row/column layout, named ranges, number-format categories, and a basic style subset. Basic cell styles include left/center/right/justified horizontal alignment, top/center/bottom vertical alignment, and text wrapping in both directions. ODS cell, row, column, and family-default styles follow ODF precedence for populated cells. Blank cells styled only through row, column, or family defaults are omitted with explicit loss. LibreOffice and Excel pad each used row to the sheet edge with one styled blank run; when that style paints no fill, border, diagonal, or shadow, the run is not expanded into cells and is reported as `blank-cell-tail-styles`. ODS print ranges on the same sheet become the Excel print area; ranges on other sheets are reported as `print-ranges` loss. Borders with their color, width and line style, also around merged cells, diagonals, turned and stacked text, indents and shrink-to-fit are mapped from ODS to Excel and reported as loss from Excel to ODS. Value-dependent alignment, direction-sensitive alignment and alignment across a selection remain explicit conversion loss. List, whole-number, decimal, text-length, constant-date (1904–9956), and whole-second time validations round-trip with input/error messages and error severity. Excel date and time bounds may use numeric serials or simple `DATE(year,month,day)` and `TIME(hour,minute,second)` formulas with literal, in-range arguments. Custom validation formulas round-trip when one contiguous range uses a local cell comparison against a number, text literal, or another local cell, or `ISBLANK`, `ISNUMBER`, or `ISTEXT` on one local cell. These predicates can be combined with `AND`, `OR`, and unary `NOT`. The ODF rule records the range's first cell as its formula base. Unsupported ODS validation expressions remain editable as ODF conditions and are reported during conversion. Unsupported Excel rules, including dynamic date formulas, subsecond times, other custom-formula functions, multiple target ranges, and dates outside the guaranteed OpenFormula range, are omitted with an explicit loss report.

The Excel-to-ODS route writes shapes, text boxes and SmartArt with text at the same place and size, with their solid fill, outline and basic text formatting; ellipses stay ellipses and other forms become rectangles. Page headers and footers, also those of first and even pages, keep their text and their page, date, time, sheet and file name fields, without font changes; pictures in them are reported as omitted. Form controls are reported as omitted.

The ODS-to-Excel route turns shapes with text into Excel text boxes of the same size and position, with their fill, outline and text formatting but without their form. Pictures keep their cell or position, and cells keep text of which only a part is formatted. Sheet headers and footers keep their text and their page, date, time, sheet and file name fields; one longer than the 255 characters Excel accepts is omitted and reported. Text formats that add words around a value become Excel text formats. Form fields and lists inside cells are reported as omitted.

Conditional formats that LibreOffice stores with the sheet, with comparisons, text, formula, duplicate, average and top or bottom conditions, become Excel rules with the fill and font of the style they apply. Conditions on dates, color scales, data bars and icon sets are reported.

The ODS-to-Excel route also maps up to 16 ordered numeric `cell-content()` comparisons or `cell-content-is-between` / `cell-content-is-not-between` conditions with literal numeric bounds on one cell style to Excel cell-value rules. Rule priority and stop-if-true preserve the first matching style. Each applied common table-cell style needs a direct background fill or supported font property. The Excel differential style receives direct text color, explicit bold/italic/underline/strikethrough on or off, one font family, and absolute font sizes from 1 to 409 points. Font-only rules do not need a fill. Range bounds must be in ascending order. Double or patterned line-through styles are not mapped.

The route covers up to 4,096 styled cells per source style on each sheet when basic styles are included. The report marks mapped rules as approximate because other ODF applied-style properties, font-family fallback lists, relative font sizes, and evaluation details are not transferred. A style with more than 16 maps or any unsupported map remains wholly unsupported. Formula bounds, other conditions, maps without a supported direct style property, and rules above the cell limit remain unsupported.

The Excel-to-ODS route maps up to 16 numeric cell-value rules with direct-RGB solid differential fills and exactly representable plain decimal bounds. Rules may share a contiguous range or use separate, nonoverlapping ranges in one sheet. It preserves priority and first-match behavior within each range when every rule except the last uses stop-if-true, and applies the maps to at most 4,096 cells in total that have no basic cell style. The report marks these mappings as approximate because Excel differential formatting and ODF applied styles have different evaluation models. Styled target cells, overlapping ranges or merges, theme or indexed fills, exponent or higher-precision bounds, mixed differential styles, noncontiguous range references, other conditions, and rules beyond the limits remain explicit conversion loss; an unsupported group leaves the sheet's conditional chain unmapped.

The ODS-to-Excel route carries the paper size, orientation, margins, scaling, page order, centering, header and footer space and manual page breaks of each sheet, and the physical width of its columns. Sheets that ODS keeps out of printing stay in the workbook and are left out of the PDF.

The ODS-to-Excel route also maps embedded column, bar, line, area, radar, scatter, pie, and doughnut charts, stacked and percentage forms included, with up to 16 series and 4,096 numeric points per series; pie requires one series. It retains category labels, series names and values, the title, approximate size and cell placement, and supported per-point solid fills, hatches, and outlines on column, bar, pie, and doughnut charts. The Excel chart receives copied values rather than a live link to the source ODS cells. Other chart styling, axes, and legend settings are not transferred, so each mapped chart is reported as an approximation. Three-dimensional charts become flat ones. Styled line points, pie or doughnut offsets, and point appearances that Excel charts cannot take are left out. Stock and bubble charts, and unsafe chart objects, are not mapped and are reported as conversion loss.

The Excel-to-ODS route maps worksheet-linked column, bar, line, pie, and doughnut charts with up to 16 series and 4,096 numeric points per series; pie requires one series. The ODS chart links to converted source cells and retains category labels, series names, title, approximate placement, and supported per-point solid fills, hatches, and outlines on column, bar, pie, and doughnut charts. Other styling, axes, legends, and interactions are not transferred, so each mapped chart is reported as an approximation. Styled line points, pivot charts, nonzero pie/doughnut point offsets, other unsupported chart types, clipped source ranges, and charts outside the conversion limits remain explicit loss.

Worksheet-source pivot tables also have a bounded two-way route. One pivot with row and/or column fields and one standard aggregate field can become an ODS data pilot, then return as an Excel pivot when its source and output are on the same sheet. The conversion report marks mapped pivots as approximate: source caches, styling, sorting, subtotals, layout details, and filter-button presentation are not transferred. Page filters, hidden or selected members, grouping, calculated fields, multiple data fields, cross-sheet sources, and source cells clipped by conversion limits remain explicit loss. ODS output cells are copied as ordinary cells; OfficeIMO does not evaluate a pivot during conversion.

For Excel-to-ODS pivot conversion, row and column grand totals must remain enabled. ODS-to-Excel conversion accepts only implicit/default totals; explicit ODF grand-total elements remain unsupported. In both directions, at least one axis field is required and at most 16 distinct row/column fields are supported. The source needs unique, nonempty headers that exactly match its field bindings, one supported standard aggregate, and no Values-axis field. The generated two-row Excel pivot footprint must fit within the declared ODS target range and cannot overlap any retained local pivot source, including sources of unsupported or later pivots, or an earlier generated output or retained merge. Excel-to-ODS also excludes pivot output ranges intersecting worksheet merges. Both ranges must retain their source cells, and performed source and target retained-range scans share a one-million-cell area budget per conversion. Range membership and collision planning also share bounded work budgets; if those budgets are exhausted, remaining affected pivots are reported as unsupported. Pivot names must be nonempty, already trimmed, and distinct without regard to case. Other pivots are reported as unsupported.

ODF permits one annotation per spreadsheet cell. An Excel threaded discussion is therefore flattened into one readable annotation transcript per cell, retaining available author, timestamp, identity, parent, resolved-state, and body metadata while reporting the thread mapping as an approximation.

Formula and address conversion uses typed Excel A1/OpenFormula syntax. Quoted worksheet names, absolute references, ranges, arrays, unions, intersections, strings, and separator changes are handled structurally; unsupported structured or external references fail closed and retain cached ODS values where available.

`ExcelOdsExportOptions` (Excel to ODS) and `OdsExcelExportOptions` (ODS to Excel, which also limits row layouts) bound rows, columns, converted cells, and merge or validation-range materialization. Content omitted by those limits or disabled style options is returned as a `Skipped` mapping rather than silently disappearing. Set `LossPolicy = OfficeLossPolicy.Fail` when a workflow must reject any approximation, skipped feature, or unsupported mapping.

## Install

```sh
dotnet add package OfficeIMO.Excel.OpenDocument
```

## Page images

The adapter renders ODS through its existing visual owner, retaining source conversion diagnostics. `ToImages`/`ToImagesAsync` return rich encoded results; `SaveAsImages`/`SaveAsImagesAsync` save them with shared limits, cancellation and file-conflict policy.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;

using var source = OdsDocument.Load("input.ods");
var options = new OdsImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = 1.5 };
IReadOnlyList<OfficeImageExportResult> images = source.ToImages(options);
OfficeConversionReport saved = await source.SaveAsImagesAsync("pages", options);
```

See the [shared image options, selection and diagnostics](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.image-export.md).

## Data conversion

`OdsDataFormats.Provider` adds ODS to `DataConversion.Convert` from OfficeIMO.Data.Conversions: ODS to and from JSON, YAML, TOML, XML, CSV and TSV, and, with `ExcelDataFormats.Provider` alongside it, to and from the Excel formats as cell values.

```csharp
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel.OpenDocument;

var options = new DataConversionOptions { Formats = { OdsDataFormats.Provider } };
DataConversion.Convert("budget.ods", "budget.json", options);
```

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.Excel` and `OfficeIMO.OpenDocument`; the adapter owns bounded feature mapping and fidelity reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |
| Export | 5 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Excel.OpenDocument` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
