---
title: Tables and Ranges
description: Excel tables with AutoFilter, data validation, and conditional formatting in OfficeIMO.Excel. Includes examples and API links.
order: 22
search_terms:
  - excel table
  - named range
  - data validation
verified: 2026-11-14
---

OfficeIMO.Excel supports structured Excel tables with AutoFilter, built-in table styles, data validation rules, and conditional formatting. These features help create professional, interactive spreadsheets.

## Creating a Table

Tables in Excel provide structured references, automatic filtering, and styling. Create a table by defining the data range and applying a style:

<figure class="imo-docs-result"><a href="/images/docs/excel-tables.webp" data-pf-media><img src="/images/docs/excel-tables.webp" alt="A sales table with a colored header row and filter buttons" width="552" height="120" loading="lazy" decoding="async" /></a><figcaption>A native Excel table with filters and a name that formulas can use.</figcaption></figure>

<!-- docs-picture: excel-tables tables.xlsx -->
```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("tables.xlsx", new ExcelCreateOptions { Theme = OfficeTheme.Modern });
var sheet = workbook.AddSheet("Sales");

// Populate data
sheet.Range("A1:D4").Values(new object?[,] {
    { "Product", "Q1", "Q2", "Q3" },
    { "Docking station", 15_000, 18_000, 21_400 },
    { "Headset", 22_000, 25_000, 24_100 },
    { "Monitor arm", 8_700, 9_900, 12_300 }
});
sheet.Range("B2:D4").NumberFormat("#,##0");

// Create a table over the data range
sheet.AddTable("A1:D4", name: "SalesTable", style: ExcelTableStyle.TableStyleMedium2);
sheet.ColumnWidth(1, ExcelColumnWidth.Characters(22));

workbook.Save();
```

## Table Styles

OfficeIMO provides access to all of Excel's built-in table styles through the `ExcelTableStyle` enum:

| Category | Examples |
|----------|---------|
| Light | `ExcelTableStyle.TableStyleLight1` through `ExcelTableStyle.TableStyleLight21` |
| Medium | `ExcelTableStyle.TableStyleMedium1` through `ExcelTableStyle.TableStyleMedium28` |
| Dark | `ExcelTableStyle.TableStyleDark1` through `ExcelTableStyle.TableStyleDark11` |

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.AddTable("A1:D10", name: "MyTable", style: ExcelTableStyle.TableStyleDark3);

workbook.Save();
```

## Table Name Validation

Table names must be unique within a workbook. OfficeIMO validates this automatically:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");

// The workbook tracks table names for uniqueness
workbook.TableNameComparer = StringComparer.OrdinalIgnoreCase;

workbook.Save();
```

By default an invalid or duplicate name is sanitized. Use `Strict` to throw instead:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.AddTable("A1:C5", name: "MyTable", style: ExcelTableStyle.TableStyleMedium2,
    validationMode: ExcelTableNameValidationMode.Strict);

workbook.Save();
```

## AutoFilter

Tables automatically include AutoFilter (drop-down filters on each column header). When you create a table, filtering is enabled by default.

For standalone AutoFilter without a formal table, add it to the range and set criteria by header:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

sheet.Range("A1:C10").AutoFilter()
    .Column("Region").Equals("North", "South")
    .Column("Amount").GreaterThanOrEqual(1000);

workbook.Save();
```

## Add a typed table

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("grades.xlsx");
var sheet = workbook.AddSheet("Data");
var table = sheet.AddTable(new[] {
    new { Name = "Alice", Score = 95, Grade = "A" },
    new { Name = "Bob", Score = 82, Grade = "B" },
    new { Name = "Carol", Score = 91, Grade = "A" }
}, new ExcelTableOptions { Name = "Grades", Style = ExcelTableStyle.TableStyleMedium9 });
workbook.Save();
```

## Data Validation

Apply data validation rules to cells to restrict user input:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Dropdown list validation
sheet.Range("B2:B100").Validation().List("High", "Medium", "Low");

// Numeric range validation
sheet.Range("C2:C100").Validation().WholeNumber(ExcelDataValidationOperator.Between, 0, 100,
    errorMessage: "Value must be between 0 and 100");

// Date validation
sheet.Range("D2:D100").Validation().Date(ExcelDataValidationOperator.Between,
    new DateTime(2025, 1, 1), new DateTime(2025, 12, 31));

workbook.Save();
```

## Conditional Formatting

Apply visual formatting rules based on cell values:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

// Highlight cells greater than a threshold
sheet.Range("B2:B100").ConditionalFormat()
    .CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10000", fillColor: OfficeColor.Parse("92D050"));

// Highlight cells with specific text
sheet.Range("A2:A100").ConditionalFormat()
    .Text(ExcelConditionalFormatType.ContainsText, "Urgent", fillColor: OfficeColor.Parse("FF0000"));

// Color scale (gradient from red to green)
sheet.Range("C2:C100").ConditionalFormat().ColorScale(OfficeColor.Parse("FF0000"), OfficeColor.Parse("00FF00"));

// Data bars
sheet.Range("D2:D100").ConditionalFormat().DataBar(OfficeColor.Parse("4472C4"));

// Icon sets
sheet.Range("E2:E100").ConditionalFormat().IconSet(ExcelIconSet.ThreeArrows);

workbook.Save();
```

Each call returns the rule it added. List, update, reorder and remove existing rules with
`sheet.GetConditionalFormattingRules`, `UpdateConditionalFormattingRule`, `ReorderConditionalFormattingRules`,
`RemoveConditionalFormattingRule` and `ClearConditionalFormatting`.

## DataTable Import

Write a `DataTable` to a sheet as a native table. `row` and `column` set the top-left cell:

```csharp
using System.Data;
using OfficeIMO;
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");
var sheet = workbook.AddSheet("Data");

var dataTable = new System.Data.DataTable();
dataTable.Columns.Add("Name", typeof(string));
dataTable.Columns.Add("Value", typeof(double));
dataTable.Rows.Add("Item A", 100.5);
dataTable.Rows.Add("Item B", 200.75);

sheet.AddTable(dataTable, new OfficeTableOptions { Name = "Items" }, row: 1, column: 1);

workbook.Save();
```

## Reading Tables

When loading an existing workbook, list the defined tables of a sheet with `GetTables()`, or of the whole workbook with `workbook.GetTables()`:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Load("existing.xlsx");
var sheet = workbook.Sheets[0];

foreach (ExcelTableInfo table in sheet.GetTables()) {
    Console.WriteLine($"Table: {table.Name}, Range: {table.Range}");
}
```
