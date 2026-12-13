---
title: Excel Workbooks
description: Overview of the OfficeIMO.Excel package for creating and manipulating Excel spreadsheets. Includes examples and API links.
order: 20
verified: 2026-11-14
---

The `OfficeIMO.Excel` package provides a higher-level API for creating, reading, and modifying Excel workbooks (`.xlsx`) without requiring Microsoft Office. It provides an editable object model over its own package layer, a report builder, and a streaming writer for large exports.

## Key Classes

| Class | Description |
|-------|-------------|
| `ExcelDocument` | Root class for creating and loading workbooks. Implements `IDisposable` and `IAsyncDisposable`. |
| `ExcelSheet` | Represents a single worksheet with cells, rows, columns, tables, and conditional formatting. |
| `ExcelTable` | An editable structured table with filters and styles. |
| `ExcelReportBuilder` | Sections, KPI rows, tables, and other report elements, reached through `sheet.Report()`. |
| `ExcelWorkbookWriter` | A bounded writer for forward-only exports, created by `ExcelDocument.CreateWriter()`. |

## Creating a Workbook

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

// Create with a file path
using var workbook = ExcelDocument.Create("report.xlsx", new ExcelCreateOptions { Theme = OfficeTheme.Modern });
var sheet = workbook.AddSheet("Sales");

sheet.Range("A1:B4").Values(new object?[,] {
    { "Product", "Revenue" },
    { "Docking station", 15_000 },
    { "Headset", 22_000 },
    { "Monitor arm", 8_700 }
});
sheet.Range("B2:B4").NumberFormat("#,##0");
sheet.AddTable("A1:B4", name: "Sales", style: ExcelTableStyle.TableStyleMedium2);
sheet.AutoFitColumns();

workbook.Save();
```

Create with a named worksheet in one call:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("report.xlsx", new ExcelCreateOptions { FirstSheetName = "Sales" });
var sheet = workbook.Sheets[0]; // "Sales" sheet
```

## Creating a Workbook in Memory

```csharp
using OfficeIMO.Excel;

using var stream = new MemoryStream();
using var workbook = ExcelDocument.Create(stream);
var sheet = workbook.AddSheet("Data");
// ... populate ...
workbook.Save();
```

## Loading an Existing Workbook

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Load("existing.xlsx");

foreach (var sheet in workbook.Sheets) {
    Console.WriteLine($"Sheet: {sheet.Name}");
}
```

## Add typed data

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("monthly.xlsx");
workbook.Properties.Title = "Monthly Report";
workbook.Properties.Creator = "OfficeIMO";
var summary = workbook.AddSheet("Summary");
summary.AddTable(new[] {
    new { Metric = "Users", Value = 1250 },
    new { Metric = "Revenue", Value = 45000 }
}, new ExcelTableOptions { Name = "Metrics" });
var details = workbook.AddSheet("Details");
details.AddTable(new[] { new { Item = "Widget A", Quantity = 100, Price = 15.99m } });
workbook.Save();
```

## Document Properties

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("props.xlsx");

workbook.Properties.Title = "Financial Report";
workbook.Properties.Creator = "Finance Team";
workbook.ApplicationProperties.Company = "Evotec";

workbook.Save();
```

## Execution Policy

Control parallel vs sequential operations for large workbooks:

```csharp
using OfficeIMO.Excel;

var workbook = ExcelDocument.Create("large.xlsx");
workbook.Execution.Mode = ExcelExecutionMode.Parallel;
workbook.Execution.MaxDegreeOfParallelism = 4;
```

## Sheet Caching

For very large workbooks, you can disable sheet wrapper caching to reduce memory:

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("Example.xlsx");

workbook.SheetCachingEnabled = false;

workbook.Save();
```

## CSV interoperability

Install the optional `OfficeIMO.Excel.Csv` adapter when a workflow needs to move data between CSV and Excel. The adapter keeps parsing and writing in `OfficeIMO.Csv`, workbook operations in `OfficeIMO.Excel`, and avoids adding CSV dependencies to Excel-only or Reader workloads.

```powershell
dotnet add package OfficeIMO.Excel.Csv
```

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;

using var workbook = ExcelDocument.Create();
ExcelCsvReport imported = workbook.ImportCsvFile("sales.csv");
workbook[imported.SheetName].SaveAsCsv("sales-roundtrip.csv");
workbook.Save("sales.xlsx");
```

`imported.DelimiterText` reports the delimiter that was actually used, including
one selected automatically by delimiter detection. `imported.TableName` reports
the sanitized, unique table name that was actually created.

Use `OfficeIMO.Reader.Excel` instead when the job is normalized extraction of workbook content for search, indexing, or AI ingestion; it does not own CSV conversion.

## Further Reading

- [Worksheets](/docs/excel/worksheets) — Cell values, formatting, formulas, and named ranges.
- [Tables and Ranges](/docs/excel/tables-ranges) — AutoFilter tables, validation, and conditional formatting.
- [Quick Start](/docs/excel/quick-start/) — Create a workbook with a table and a chart, and read it back.
- [Styles and Number Formats](/docs/excel/styles-number-formats/) — Fonts, fills, borders, number formats, and conditional formatting.
- [Formulas and Named Ranges](/docs/excel/formulas/) — Write and calculate formulas, define names, and inventory formulas.
- [Charts](/docs/excel/charts/) — Native charts from objects, ranges, and tables.
- [Import and Export Data](/docs/excel/import-export-data/) — Objects, DataTable, IDataReader, and CSV.
- [Large Files and Streaming](/docs/excel/large-files/) — Bounded-memory writers and forward-only readers.
- [Protect Sheets and Workbooks](/docs/excel/protection/) — Sheet and structure protection, and encryption.
