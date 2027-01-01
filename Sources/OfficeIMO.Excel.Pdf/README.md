# OfficeIMO.Excel.Pdf - Excel to PDF export

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Excel.Pdf)](https://www.nuget.org/packages/OfficeIMO.Excel.Pdf)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Excel.Pdf?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Excel.Pdf)

`OfficeIMO.Excel.Pdf` exports `OfficeIMO.Excel` workbooks to PDF through the first-party `OfficeIMO.Pdf` engine. It also imports logical PDF tables into editable Excel worksheets.

## Install

```powershell
dotnet add package OfficeIMO.Excel.Pdf
```

## Quick start

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;

using var workbook = ExcelDocument.Load("report.xlsx");
workbook.SaveAsPdf("report.pdf");
```

## Examples

### Export selected sheets with worksheet print settings

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;

using var workbook = ExcelDocument.Load("monthly-report.xlsx");

var options = new ExcelPdfExportOptions {
    Sheets = new[] { new OfficeSheetSelector("Summary"), new OfficeSheetSelector("Revenue"), new OfficeSheetSelector("Costs") },
    WorksheetFeatures = ExcelPdfWorksheetFeatures.All,
    PageSize = OfficePageSizes.A4.Landscape(),
    Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Centimeters(1.2))
};

workbook.SaveAsPdf("monthly-report.pdf", options);
```

### Export with the number and date formats of a culture

```csharp
using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;

using var workbook = ExcelDocument.Load("umsatz.xlsx");

// 1.5 prints as 1,5 in cells and charts, and dates use German month names.
workbook.SaveAsPdf("umsatz.pdf", new ExcelPdfExportOptions {
    Culture = CultureInfo.GetCultureInfo("de-DE")
});
```

### Export a workbook to bytes or a stream

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;

using var workbook = ExcelDocument.Load("statement.xlsx");

using var pdf = workbook.ToPdf();
byte[] pdfBytes = pdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

using var stream = File.Create("statement.pdf");
workbook.SaveAsPdf(stream);
```

PDF export admits at most 5,000,000 used cells across its selected ranges by default; a bounded read counts every position as used. The ranges can span up to 12,000,000 positions, used or empty, or 2,000,000 in the `FlowTable` layout. Set `ExcelPdfExportOptions.MaxMaterializedWorksheetCells` to change the used-cell limit; the ranges can then span eight times as many positions. Raise it only for a trusted workbook when the host has enough memory for a larger export. The converter rejects a range before reading it if the aggregate limit would be exceeded.

### Surface mapping warnings

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;

using var workbook = ExcelDocument.Load("dashboard.xlsx");
var options = new ExcelPdfExportOptions {
    IncludeSheetHeadings = true
}.Profile(OfficeConversionProfile.Faithful);

options.PdfOptions.TextFallbacks = PdfTextFallbackFeatures.Default;
options.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreateTrustedHost();

OfficeConversionReport report = workbook.SaveAsPdf("dashboard.pdf", options);
foreach (OfficeDiagnostic finding in report.Diagnostics) {
    Console.WriteLine($"{finding.Code}: {finding.Message}");
}
```

## What it maps

- Workbook sheets, selected sheet lists, visible used ranges, print areas, page setup, margins, orientation, and worksheet page breaks.
- Right-to-left worksheet views reverse physical column order, keeping column widths, merged cells, repeated print titles and anchored objects with their source columns.
- A sheet without stored margins prints with Excel's Normal margins: 0.7 inch left and right, 0.75 inch top and bottom, and 0.3 inch header and footer margins. Header and footer text lines up with the sheet's left and right margins. `Margins` or explicit `PdfOptions` margins override this.
- A single column wider than the printable width prints once, cut at the page edge, rather than continuing on another page.
- Repeated print-title rows and columns, headers, footers, page/date/time/sheet/workbook tokens, and supported header/footer images.
- Cell display values, common number formats, fills, font emphasis, alignment, borders, merged cells, links, row heights, column widths, conditional fills/data bars/icons, and table layout primitives. General alignment follows stored cell types: numeric and date values align right, Booleans align center, and text retains its text alignment. Boolean display uses `TRUE` and `FALSE`.
- Numeric cell text uses the Excel owner's display formatter, including optional decimal placeholders, single-digit scientific mantissas with exponent sign/case/padding, percentage scaling, grouping, negative sections, quoted/escaped numeric literals, literal percent signs, and the `[Red]` format color. Stored numeric precision is preserved before formatting, including values immediately beside a fraction midpoint. Other format colors are not projected. Imported formats use at most four sections; extra sections do not affect display selection.
- Text cells and text formula caches retain their text and font color, even when the text looks numeric and the cell has a numeric, date, or elapsed-time format.
- Supported worksheet images, including AVIF and, with a registered codec, HEIC, and common chart snapshots through shared OfficeIMO drawing primitives. Pictures keep their crop, rotation, mirroring, click link and alternative text.
- SVG pictures drawn as PDF vector content at their placed size. An SVG part the PDF writer cannot read exports the stored PNG fallback, and SVG paint the vector writer cannot express is rasterized at the placed size; both report `svg-image-raster-fallback`.
- Deterministic profile presets through `ExcelPdfExportOptions.Profile(...)`. Applying a profile always resets the complete profile-owned option set, so reusing an options instance is history-independent.
- Shared `PdfOptions.TextFallbacks` and `PdfOptions.ResourcePolicy` controls for Unicode, symbols, emoji, and host-resource trust. The balanced default uses installed fonts while denying arbitrary local and remote reads; portable deterministic mode is explicit.
- Source-faithful zero-options output: worksheet-name headings are opt-in through `IncludeSheetHeadings`.
- Per-operation conversion findings through `OfficeConversionReport.Diagnostics`. Clipped cells are reported with one diagnostic per clipping code (`table-cell-content-clipped`, `table-cell-paint-clipped`, `table-cell-canvas-clip-paint-clipped`) per contiguous range of a sheet, such as `Sales!C2:C10001`, with the cell count and sample cells; set `DiagnosticsDetail = ExcelPdfDiagnosticsDetail.PerCell` for the earlier report of every occurrence, where a merged cell can produce more than one.

Worksheet print areas are exported separately, in their stored order, with each area starting on a new page. Both worksheet layouts honor local A1 cells and ranges, whole-row and whole-column selections, and multiple areas. Content outside the selected areas is excluded. Repeated title rows, first/even/odd headers and footers, and page numbering belong to the worksheet and continue across its areas. Internal links to a cell appearing in several areas target its first exported occurrence. Invalid or external print-area references are rejected instead of widening the selection to the used range.

Worksheets print at the scale their page setup asks for: 100 % unless the sheet stores a manual scale or fit-to-page settings, as in Excel. Content wider or taller than a page is never shrunk silently. Cells continue on further pages, and a chart, picture or shape that crosses a page edge continues on the page that holds the following rows or columns; one that extends past the last row or column gets its own continuation pages.

The worksheet canvas follows Excel's display rules for cell text. Text spills into empty neighbouring cells: left-aligned text to the right, right-aligned text to the left, centred text both ways. It stops at a cell that holds a value and never spills from wrapped, shrink-to-fit, rotated or merged cells. Without a print area, text in the last column can run on to the page edge. Numbers and dates never spill: a General number is rounded to the column width, and any other number or date that does not fit shows `####`. Rows without a stored height grow to fit their largest font and their wrapped text. Wrapped text ends a line after a space or a hyphen, as in Excel, and lines have the distance Excel prints for the 20 measured fonts. Text at the bottom of a row stands on one line across its cells, justified and distributed cells spread their lines over the height of the cell, and indents move text from the side it is aligned to. Formulas saved without a cached result are calculated for the PDF without changing the workbook; formulas the built-in calculator cannot evaluate are exported blank and reported. Formulas that read another workbook use the values stored with its link, without opening that file. A pivot table saved without its output cells is calculated from its source range in an in-memory copy and keeps its compact, outline or tabular form, or is reported when it cannot be. Pivot tables print with the colors of their built-in pivot style.

Worksheet fit-to-page mode includes retained image, chart, and shape extents before choosing page breaks, and defaults each omitted fit dimension to one page. A zero dimension leaves that axis unlimited. Manual scaling remains active when fit-to-page mode is disabled, even when the file retains cached fit dimensions.

Bubble charts use aligned X/Y/size triples, the authored bubble scale percentage,
and area or width sizing through the same Core bubble renderer as PNG export.
Automatic per-series colours remain resolved from the workbook theme and chart
style. A caller-supplied `ChartStyle` palette replaces automatic colours.
Bubble diameters and automatic axis ranges follow Office. Negative-size bubbles are
left out, or drawn in white with a black outline when `showNegBubbles` is set. Invalid
bubble settings and flat projections of 3-D bubbles emit `ExcelChartBubbleSettingsApproximated`.

Worksheet horizontal and vertical print centering position the scaled scene inside its print margins. Supported DrawingML shapes and text boxes use the same shape/text drawing owner as PNG export; `UseWorksheetImages = false` omits these objects as well as pictures. Unsupported objects produce a conversion warning. Header and footer pictures resolve their VML image relationships, including imported files with an undeclared standard relationship prefix or a stale relationship identifier.

The default worksheet canvas preserves authored font sizes in wrapped cells. A cell with shrink-to-fit enabled reduces its own text without changing neighboring cells; wrapping takes precedence when both settings are present.

`WorksheetCanvas` paginates using worksheet row heights and column widths, repeats configured title columns on horizontal pages, and applies the worksheet's down-then-over or over-then-down page order. Title columns left of a print area are included without exporting the intervening columns. A title column repeats after the page sequence reaches it; it is not moved onto an earlier page. Titles already inside a page's body are emitted once; titles beyond the print area's last column are excluded. Manual breaks remain on axes with an unlimited fit count, while a constrained fit axis determines its own page boundaries. Unspecified cell vertical alignment uses Excel's bottom alignment; explicit top and center settings take precedence.

Column character units use the workbook default font. When its registered named font covers the decimal digits, the canvas uses that font's maximum digit advance and point size to size columns. Implicit columns derive their width from the worksheet's base column width plus the format's margin and gridline allowance. Authored default and per-column widths already include that allowance. A larger cell or header font does not change those units. Trusted local exports can use installed document fonts when both `ResourcePolicy.AllowSystemFontEmbedding` and `ResourcePolicy.AllowDocumentFontEmbedding` are enabled. If the default font is unavailable, the canvas retains its width estimate. Excel prints rows and columns in other sizes than it shows on the screen. For 20 common workbook fonts, among them Calibri, Aptos, Aptos Narrow, Arial, Times New Roman and Segoe UI, the canvas follows the sizes measured in Excel's PDF files at 600 DPI and moves pictures, charts and shapes with the cells. Other workbook fonts keep the sizes of the screen.

The canvas draws the gridlines and the row and column headings that a sheet asks to print, as Excel does. They take room on every page, so a sheet with headings can need more pages. Headings repeat on each page and over repeated title rows and columns, and the grid reaches to the last row and column that a drawing covers. Without a print area, `HeaderRowCount` or `MaxRowsPerSheet` such a sheet prints from cell A1. It starts at its first value instead when the blank cells before the values of all such sheets would exceed `MaxMaterializedWorksheetCells`. Gridlines leave out filled and merged cells and text that runs over empty cells.

`FlowTable` reflows cells into PDF tables and repeats title columns across requested horizontal chunks. Fit-to-height scales cell fonts, padding, and minimum row heights together. Rows can grow to retain their laid-out text, so this mode does not promise worksheet page counts.

Print-title rows can start inside the print area. Canvas automatic pages and both layouts' manual row chunks repeat only title rows reached before the current body segment, including a break within a title block. Flow-table automatic continuation still repeats leading header rows; title rows starting later in a single flowing table are not repeated automatically.

Tagged PDF output preserves structured-table header cells below titles or other worksheet content, including when worksheet cell styles are disabled or the table style is unknown. Only cells inside a source table's enabled header row receive column-header tags. This does not make those rows repeat or change their formatting.

Manual row and column breaks also divide merged cells. Each fragment retains the original cell's full text box for wrapping and alignment, then clips it to that page. Flow-table cell images retain their full-cell placement and clip to each fragment; canvas images retain worksheet coordinates. Outer borders stay at the original merge edges. Diagonal borders retain their full-cell slope on the fragment containing the source anchor. Worksheet formatting keeps Excel's default bottom alignment when the source cell has no explicit alignment. Breaks on constrained fit axes still follow the fit settings.

## Current limits

- Workbook content is read through `OfficeIMO.Excel`; layout and PDF writing use `OfficeIMO.Pdf`.
- Some worksheet content is not drawn. Each sheet that has it reports one omission with a count: comments and notes (`comments-omitted`, counted per commented cell), sparklines (`sparklines-omitted`), native in-cell pictures (`worksheet-image`), embedded objects without a stored picture (`embedded-objects-omitted`) and form or ActiveX controls (`form-controls-omitted`). Pictures, charts, SmartArt and drawings that cannot be exported are reported as omissions too.
- SmartArt is drawn with the worksheet canvas, from the drawing Office stored in the file. A diagram without a drawing that matches its text is laid out by the layout definition in the file. One whose definition cannot be followed, and any shape of a diagram that cannot be drawn, is reported as `worksheet-smart-art`.
- The flow-table layout does not draw the gridlines and the row and column headings that a sheet asks to print.
- Worksheet-canvas conditional icons use shared vector artwork and reserve space before cell text. The flow-table profile retains generic indicators; exact native icon pixels and print insets are not guaranteed.
- Shapes paint above worksheet pictures and charts. Mixed DrawingML object stacking and rich-text runs within a shape are not fully reproduced.
- Worksheet column widths and fit scaling use layout estimates. Exact Excel printer geometry and derived fit percentages are not guaranteed; fit-to-width documents can have different scale and page counts. Use producer comparisons for workflows that depend on identical pagination.
- PDF import is structured-data recovery. It reconstructs detected tables as worksheets; `SourceScope` and `HasOmittedPageContent` report text, source vector graphics, images, links, forms, annotations, or actions that are not represented by those tables. `HasLoss` and `ThrowIfLoss()` include both that omitted page content and table-row truncation.
- The current reverse route recovers detected tables and structured values; arbitrary PDF page art is reported rather than presented as an editable workbook. Open recovery work is tracked in the repository [roadmap](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Roadmap/pdf.md#pdf-to-office-and-html).

## Related packages

- [OfficeIMO.Excel](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel/README.md) - Excel workbook model.
- [OfficeIMO.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf/README.md) - PDF engine.
- [OfficeIMO.Html.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Html.Pdf/README.md) - HTML/PDF bridge.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`.
- License: MIT.
- Repository: [EvotecIT/OfficeIMO](https://github.com/EvotecIT/OfficeIMO)

## Dependency footprint

- **External:** None beyond the dependencies of its OfficeIMO format packages; no native or commercial PDF renderer.
- **OfficeIMO:** `OfficeIMO.Excel`, `OfficeIMO.Pdf`, and `OfficeIMO.Core` own layout mapping, rendering, table recovery, and reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 1 | 2 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Excel.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
