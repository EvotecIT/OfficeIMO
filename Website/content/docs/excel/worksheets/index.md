---
title: Worksheets
description: Working with Excel worksheets in OfficeIMO.Excel — cells, formatting, formulas, and named ranges. Includes examples and API links.
order: 21
search_terms:
  - add sheet
  - excel worksheet
  - freeze panes
  - column width
verified: 2026-11-14
---

The `ExcelSheet` class represents a single worksheet within an Excel workbook. It provides access to cells, ranges, rows, columns, formatting, formulas, named ranges, page setup, and the sheet view.

Rows and columns are 1-based, as in Excel. `sheet.Cell("B4")` and `sheet.Cell(4, 2)` return a lightweight `ExcelCell` handle, and `sheet.Range("A1:D1")` returns an `ExcelRange`. Cell and range methods return the same handle, so calls can be chained. The examples after the first one assume a `sheet` created as shown there.

## Creating Worksheets

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("worksheets.xlsx");

// Add worksheets
var sales = workbook.AddSheet("Sales");
var inventory = workbook.AddSheet("Inventory");
var summary = workbook.AddSheet("Summary");

workbook.Save();
```

### Sheet Name Validation

By default, OfficeIMO validates sheet names against Excel's rules (no special characters like `:`, `\`, `/`, `?`, `*`, `[`, `]`; maximum 31 characters). You can control validation behavior:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("names.xlsx");
var sheet = workbook.AddSheet("Q1/Q2 [draft]", ExcelSheetNameValidationMode.Sanitize);
// Invalid characters are removed from the name
Console.WriteLine(sheet.Name);
```

## Cell Values

Address cells with A1 references or with row and column numbers. `SetValue` keeps the .NET type: numbers stay numbers, dates become Excel dates, and booleans become `TRUE`/`FALSE`.

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Text
sheet.Cell("A1").Value("Name");
sheet.Cell("B1").Value("Score");

// Numbers
sheet.Cell("A2").Value("Alice");
sheet.Cell("B2").Value(95.5);

// Dates
sheet.Cell("A3").Value("Start Date");
sheet.Cell(3, 2).Value(new DateTime(2026, 11, 2));

// Booleans
sheet.Cell("A4").Value("Active");
sheet.Cell("B4").Value(true);

// Several values at once
sheet.Range("D1:E2").Values(new object?[,] {
    { "Region", "Revenue" },
    { "North", 27_500m }
});

// Read values back
double score = sheet.Cell("B2").GetValue<double>();
string text = sheet.Cell("B3").GetFormattedText();

workbook.Save();
```

## Cell Formatting

Format a block of cells through its range rather than cell by cell: one range call applies the style once.

### Number Formats

Number formats use Excel's format codes:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Currency
sheet.Cell("B2").NumberFormat("$#,##0.00");

// Date
sheet.Cell("B3").NumberFormat("yyyy-mm-dd");

// Percentage, applied to a whole range
sheet.Range("C2:C10").NumberFormat("0.00%");

workbook.Save();
```

For columns written from objects, `sheet.ColumnStyleByHeader("Revenue").Currency(decimals: 2)` applies a preset by header name. See [Styles and Number Formats](/docs/excel/styles-number-formats/).

### Font Styling

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.Cell("A1")
    .Bold()
    .Italic()
    .FontSize(OfficeLength.Points(14))
    .FontFamily("Arial")
    .Color(OfficeColor.Parse("FF0000"));  // Red text

workbook.Save();
```

### Cell Fills and Borders

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.Range("A1:B1")
    .FillColor(OfficeColor.Parse("4472C4"))   // Blue background
    .Color(OfficeColor.Parse("FFFFFF"))       // White text
    .Border(ExcelBorderStyle.Thin, OfficeColor.Parse("1F3864"));

workbook.Save();
```

### Alignment

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.Cell("A1")
    .HorizontalAlignment(ExcelHorizontalAlignment.Center)
    .VerticalAlignment(ExcelVerticalAlignment.Center)
    .WrapText();

workbook.Save();
```

## Formulas

Set formulas with `SetFormula`, using standard Excel syntax without the leading `=`:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.Cell("A1").Value(100);
sheet.Cell("A2").Value(200);
sheet.Cell("A3").Value(300);

// SUM formula
sheet.Cell("A4").Formula("SUM(A1:A3)");

// AVERAGE formula
sheet.Cell("A5").Formula("AVERAGE(A1:A3)");

// IF formula
sheet.Cell("B1").Formula("IF(A1>150,\"High\",\"Low\")");

// VLOOKUP, COUNTIF, and other functions work the same way
sheet.Cell("C1").Formula("COUNTIF(A1:A3,\">150\")");

workbook.Save();
```

Call `workbook.Calculate()` to compute the supported functions and cache their results. See [Formulas and Named Ranges](/docs/excel/formulas/).

## Column Width and Row Height

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Set column width
sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(25));
sheet.SetColumnWidth(2, ExcelColumnWidth.Length(OfficeLength.Centimeters(3)));
sheet.SetRowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(24)));

// Auto-fit (requires data to be populated first)
sheet.AutoFitColumn(1);
sheet.AutoFitColumns();

workbook.Save();
```

## Named Ranges

Create named ranges for use in formulas and references. A sheet-level name is visible only on that sheet; a workbook-level name is visible everywhere.

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("named.xlsx");
var sheet = workbook.AddSheet("Data");
sheet.Range("A1:C10").NumberFormat("#,##0");

// Workbook-level name
workbook.SetNamedRange("SalesData", "'Data'!A1:C10");

// Sheet-level name
sheet.SetNamedRange("FirstValue", "A1");

// Use the named range in a formula
sheet.Cell("D1").Formula("SUM(SalesData)");

workbook.Save();
```

## Page Setup

Configure print settings:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
sheet.PageSetup.FitToWidth = 1;
sheet.PageSetup.FitToHeight = 0;  // 0 = as many pages as needed
sheet.PageSetup.Margins(ExcelMarginPreset.Narrow);
sheet.PageSetup.PrintArea = "A1:F40";
sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1);

workbook.Save();
```

## Sheet Headers and Footers

Each header and footer has left, center and right sections. Excel codes such as `&P` (page), `&N` (pages) and `&D` (date) are kept.

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.PageSetup.Header.Center.Text = "Monthly Sales Report";
sheet.PageSetup.Footer.Left.Text = "Page &P of &N";
sheet.PageSetup.Footer.Right.Text = "&D";
sheet.PageSetup.Header.Right.Image(File.ReadAllBytes("logo.png"), "image/png");

// A different first page
sheet.PageSetup.DifferentFirstPage = true;
sheet.PageSetup.FirstPageHeader.Center.Text = "Monthly Sales Report - cover";

workbook.Save();
```

## Images

Add an image anchored at a cell:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.AddImage("A10", "chart.png", new ExcelImageOptions {
    Width = OfficeLength.Pixels(400),
    Height = OfficeLength.Pixels(300)
});

workbook.Save();
```

## Freezing Panes

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Freeze the top row
sheet.View.Freeze(topRows: 1);

// Freeze the first column
sheet.View.Freeze(leftColumns: 1);

// Freeze both (top-left corner stays fixed)
sheet.View.Freeze(1, 1);

workbook.Save();
```

Gridlines, zero values, row and column headings, direction and zoom are on `sheet.View` too:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.View.ShowGridlines = false;
sheet.View.ZoomScale = 90;

workbook.Save();
```

## Iterating Over Sheets

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Load("data.xlsx");

foreach (var sheet in workbook.Sheets) {
    Console.WriteLine($"Sheet '{sheet.Name}' uses {sheet.UsedRange.Address}");
}
```
