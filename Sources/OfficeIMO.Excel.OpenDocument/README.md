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

The adapter maps worksheets, typed cell values, formulas, hyperlinks, comments and ODF annotations, merges, row/column layout, named ranges, number-format categories, and a basic style subset. Basic cell styles include left/center/right/justified horizontal alignment, top/center/bottom vertical alignment, and text wrapping in both directions. ODS cell, row, column, and family-default styles follow ODF precedence for populated cells. Blank cells styled only through row, column, or family defaults are omitted with explicit loss. LibreOffice and Excel pad each used row to the sheet edge with one styled blank run; when that style paints no fill, border, diagonal, or shadow, the run is not expanded into cells and is reported as `blank-cell-tail-styles`. ODS print ranges on the same sheet become the Excel print area; ranges on other sheets are reported as `print-ranges` loss. Borders with their color, width and line style, also around merged cells, diagonals, turned and stacked text, indents and shrink-to-fit are mapped from ODS to Excel and reported as loss from Excel to ODS. Value-dependent alignment, direction-sensitive alignment and alignment across a selection remain explicit conversion loss. List, whole-number, decimal, text-length, constant-date (1904–9956), and whole-second time validations round-trip with input/error messages and error severity. Excel date and time bounds may use numeric serials or simple `DATE(year,month,day)` and `TIME(hour,minute,second)` formulas with literal, in-range arguments. Lists that take their values from cells, also on another sheet, or from a name round-trip, as do bounds that are cells or formulas and custom formulas. The ODF rule records the first cell of its range as its formula base. A formula with relative references needs one range in Excel and a rectangle of cells in ODS. Rules with structured or external references, subsecond times, incomplete formulas, and constant dates outside the guaranteed OpenFormula range are omitted with an explicit loss report.

The Excel-to-ODS route writes shapes, text boxes and SmartArt with text at the same place and size, with their solid fill, outline and basic text formatting; ellipses stay ellipses and other forms become rectangles. Page headers and footers, also those of first and even pages, keep their text and their page, date, time, sheet and file name fields, without font changes; pictures in them are reported as omitted. Form controls are reported as omitted.

The ODS-to-Excel route turns shapes with text into Excel text boxes of the same size and position, with their fill, outline and text formatting but without their form. Pictures keep their cell or position, and cells keep text of which only a part is formatted. Sheet headers and footers keep their text and their page, date, time, sheet and file name fields; one longer than the 255 characters Excel accepts is omitted and reported. A title, and a file name without its extension, become plain text, because Excel has no field for them. Shapes that are turned keep their place and angle. Text formats that add words around a value become Excel text formats. Form fields and lists inside cells are reported as omitted.

Number formats convert both ways with their own parts for negative numbers, zero and text, their conditions, the eight named colors, currency and other text, optional decimals, leading zeros, fractions, scientific notation and numbers shown in thousands or millions. Missing digits after the decimal point that Excel shows as blanks (`0.??`) become one blank in ODS. After decimals that always show (`0.0??`), ODF replaces those of whole numbers too, so they are reported. Those before it (`???0`) keep their width in LibreOffice, while other applications show zeros, so they are reported. Excel formats that use numbered colors or name only a language keep their basic digits in ODS and are reported.

Date and time formats convert both ways with their order, separators, month and day names, fractions of a second and language. The language is that of the format, or that of the cell when the format follows it. Excel shows a value as a percentage only with a percent sign, so an ODS percentage without one gets it and is reported as an approximation. Excel dates with one-letter months, colors, or another calendar or other digits become ISO dates in ODS and are reported. Times and durations are written as ODF times.

Conditional formats convert both ways in the form that LibreOffice stores with the sheet: comparisons, text, formulas, duplicate and unique values, averages, top and bottom values, dates, color scales, data bars and icon sets. Rules keep their order, their cells and the fill and font of their style.

- **Excel to ODS**: the conditions are repeated as style maps on the cells in use, for applications that read only the ODF standard. Maps cannot express duplicates, averages, top and bottom values, dates, scales, bars and icons. Averages with standard deviations become formula rules with the same bounds as in Excel. Reversed or custom icon sets, and formulas without an OpenFormula equivalent are reported as unsupported. Borders and number formats of a rule, and the border and right-to-left direction of a data bar, are left out and reported as `conditional-formatting-looks`.
- **ODS to Excel**: conditions on the days of a year become formula rules, because Excel has no such rule. Style maps on cells become Excel rules too when the sheet does not list the same condition. They take number comparisons and ranges, and up to 4,096 separate areas per rule. The applied style gives its background fill, text color, bold, italic, underline, strikethrough, font family and absolute font size.
- The cell limit of the options bounds the cells and areas that rules name. The report marks converted rules as approximate, because the applications evaluate and draw them on their own.

The ODS-to-Excel route carries the paper size, orientation, margins, scaling, page order, centering, header and footer space and manual page breaks of each sheet, and the physical width of its columns. Sheets that ODS keeps out of printing stay in the workbook and are left out of the PDF.

Charts convert both ways: column, bar, line, area and pie charts, flat or three-dimensional, with their stacked and percentage forms, and radar, scatter, doughnut, stock and bubble charts. A chart has up to 256 series with 32,000 numeric points each; a pie has one series.

- **Combined charts** mix columns, lines and areas, and put series on a second value axis. Bars combine only with bars. ODF has one stacking setting for a whole chart, so a chart whose groups are stacked in different ways is reported instead, except for plain lines over stacked columns or areas. Scatter, pie, radar, stock, bubble and three-dimensional series do not combine.
- **Empty value cells** stay empty, and the chart keeps whether it leaves a gap there, connects the points beside it or shows zero.
- **Stock charts** have high, low and closing values, and optionally opening values before them. ODF names the low values first, so the series change places. ODF ticks for opening and closing values become bars in Excel and are reported.
- **Bubble charts** keep the cells of the X values, Y values and sizes of every series, which may lie apart. ODF always sizes bubbles by area. An Excel bubble scale, sizes shown as widths and bubbles with negative sizes are reported.
- **Three-dimensional charts** keep whether the series stand behind each other, and bars keep their box, cylinder, cone or pyramid form. Cones and pyramids that taper towards the largest value become complete ones and are reported. Viewing angles are not transferred. ODF charts that combine three-dimensional kinds become flat in Excel.
- **Pie and doughnut charts** keep the angle of their first slice, and doughnuts the size of their hole within the 10 to 90 percent that Excel takes.
- Charts keep category labels, series names, title, approximate size and position, and the solid fills, hatches and outlines of single columns, bars and slices. Other styling, axis settings, legends and interactions are not transferred, so each converted chart is reported as an approximation.
- **Excel to ODS**: the chart stays linked to the converted cells. Its series may lie apart and on different sheets, but except in scatter and bubble charts they share one range of categories. Charts without names or categories, with categories on several levels or with names or numbers typed into them, pivot charts, surface charts, Excel 2016 charts, styled line points and pulled-out slices are reported with their reason.
- **ODS to Excel**: the chart receives copied values. Styled line points, pulled-out slices and point appearances that Excel cannot take are left out. Surface, filled radar, Gantt and unsafe chart objects are reported.

Pivot tables over worksheet cells convert both ways, also when their source is on another sheet. They keep:

- row, column and page fields, and one or more values with their function and the place of the values between the other fields;
- the selected item of a page filter, and the hidden items of any field;
- number groups with start, end and step, and date groups by year, quarter and month. Excel to ODS also writes days, hours, minutes and seconds;
- groups of hand-picked items with their names, from Excel to ODS;
- label, value and date filters, from Excel to ODS, as the items that they hide. A filter that leaves an item out under some outer items only, such as the best product of each region, becomes a filter of the source records;
- values shown as a percentage of the row, column or grand total, as an index, a running total, or a difference from the previous or next item;
- the grand totals of rows and columns.

The report marks converted pivots as approximate, because caches, styles, layout, sorting, subtotals, value captions and filter buttons are not transferred. OfficeIMO copies the cells of a pivot as they are and does not calculate them again during conversion. ODF has no label, value or date conditions, so a converted filter keeps the result it had and does not follow later changes of the source data. Filters that follow today's date, filters whose result depends on a tie, groups of groups, and filters of the source records that need more than 1,000 conditions are reported. Calculated fields, values shown as a share of their parent or as a rank, and values compared with one named item have no counterpart and are reported with their reason, as are pivots over tables, named ranges or external data. ODF names an item by the text of its cell and Excel by its value, so a pivot that selects or hides an item is reported when that text and value do not belong to each other alone, for example with rounded numbers.

A pivot needs one to 16 different row and column fields, unique nonempty headers that match its fields, and a name that is trimmed and not used by another pivot. Its source and output must be converted completely, without merged cells in the output, and an ODS pivot must fit in its declared target range without covering the source or output of another one. ODS to Excel checks at most one million cells of these ranges per conversion, and Excel to ODS limits the same check by its work; the groups of numbers and dates count toward the limits as well. Pivots beyond them are reported as unsupported.

ODF permits one annotation per spreadsheet cell. An Excel threaded discussion is therefore flattened into one readable annotation transcript per cell, retaining available author, timestamp, identity, parent, resolved-state, and body metadata while reporting the thread mapping as an approximation.

Formula and address conversion uses typed Excel A1/OpenFormula syntax. Quoted worksheet names, absolute references, ranges on other sheets, arrays, unions, intersections, strings, and separator changes are handled structurally; unsupported structured or external references fail closed and retain cached ODS values where available.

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
