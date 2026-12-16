---
title: Styles and Number Formats
description: Format Excel cells, ranges, and table columns with fonts, fills, borders, alignment, number formats, and conditional formatting in OfficeIMO.Excel.
order: 24
packages:
  - OfficeIMO.Excel
search_terms:
  - excel formatting
  - number format
  - cell style
  - conditional formatting
verified: 2026-11-14
---

Rows and columns are 1-based, as in Excel. `sheet.Cell("B4")` returns a lightweight cell handle and `sheet.Range("A1:D1")` returns a range. Format blocks of cells through a range: one range call applies the style once instead of cell by cell.

## Format cells and ranges

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Budget.xlsx");
ExcelSheet sheet = book.AddSheet("Budget");

sheet.Range("A1:C3").Values(new object?[,] {
    { "Item", "Cost", "Share" },
    { "Laptops", 18_500m, 0.72 },
    { "Licenses", 7_250m, 0.28 },
});

sheet.Range("A1:C1")
    .Bold()
    .FillColor(OfficeColor.Parse("D9EAF7"))
    .HorizontalAlignment(ExcelHorizontalAlignment.Center)
    .Border(ExcelBorderStyle.Thin, OfficeColor.Parse("8EA9C1"));

sheet.Range("B2:B3").NumberFormat("#,##0.00");
sheet.Range("C2:C3").NumberFormat("0.0%");
sheet.Cell("A3").Italic().FontColor(OfficeColor.Parse("595959"));

sheet.ColumnWidth(1, ExcelColumnWidth.Characters(24));
sheet.View.Freeze(topRows: 1);

book.Save();
```

### PowerShell

```powershell
New-OfficeExcel -Path .\Budget.xlsx {
    ExcelSheet 'Budget' {
        Set-OfficeExcelCell A1 'Item'
        Set-OfficeExcelCell B1 'Cost'
        Set-OfficeExcelCell A2 'Laptops'
        Set-OfficeExcelCell B2 18500 -NumberFormat '#,##0.00'
        Set-OfficeExcelColumn A -Width 24
    }
}
```

## Format a table column by header

When the data came from objects, style a column by its header name instead of by address. The builder applies number formats such as `Currency`, `Percent`, `Number`, `Date`, and `Integer`.

### C#

<figure class="imo-docs-result"><a href="/images/docs/excel-column-formats.webp" data-pf-media><img src="/images/docs/excel-column-formats.webp" alt="A table with currency and percentage columns and one overdue row filled red" width="441" height="150" loading="lazy" decoding="async" /></a><figcaption>Formats follow the column names, so moving a column does not break them.</figcaption></figure>

<!-- docs-picture: excel-column-formats Regions.xlsx -->
```csharp
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Excel;

var rows = new[] {
    new { Region = "North", Revenue = 27_500m, Margin = 0.21, Status = "Paid" },
    new { Region = "South", Revenue = 8_900m, Margin = 0.17, Status = "Overdue" },
    new { Region = "East", Revenue = 19_300m, Margin = 0.24, Status = "Paid" },
    new { Region = "West", Revenue = 12_750m, Margin = 0.19, Status = "Invoiced" }
};

using var book = ExcelDocument.Create("Regions.xlsx", new ExcelCreateOptions { Theme = OfficeTheme.Modern });
ExcelSheet sheet = book.AddSheet("Regions");
sheet.AddTable(rows, new ExcelTableOptions { Name = "Regions", Style = ExcelTableStyle.TableStyleMedium2 });

sheet.ColumnStyleByHeader("Revenue").Currency(decimals: 0, CultureInfo.GetCultureInfo("en-US"));
sheet.ColumnStyleByHeader("Margin").Percent(decimals: 1);
sheet.ColumnStyleByHeader("Status").FillColorWhenTextEquals("Overdue", OfficeColor.Parse("FEE2E2"));
sheet.AutoFitColumns();

book.Save();
```

### PowerShell

```powershell
Open-OfficeExcel -Path .\Regions.xlsx {
    ExcelSheet 'Regions' {
        Set-OfficeExcelColumn -Header Revenue -Table Regions -Style Currency -Decimals 0
        Set-OfficeExcelColumn -Header Status -Table Regions -BackgroundByText @{ Overdue = '#FEE2E2'; Paid = '#DCFCE7' }
    }
}
```

## Add conditional formatting

Conditional formats stay live in Excel: they re-evaluate when the values change.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Scores.xlsx");
ExcelSheet sheet = book.AddSheet("Scores");
sheet.Range("A1:B4").Values(new object?[,] {
    { "Team", "Score" }, { "Blue", 82 }, { "Green", 64 }, { "Red", 91 }
});

sheet.Range("B2:B4").ConditionalFormat().DataBar(OfficeColor.Accent1);
sheet.Range("B2:B4").ConditionalFormat()
    .CellIs(ExcelConditionalFormattingOperator.LessThan, "70", fillColor: OfficeColor.Parse("FEE2E2"));

book.Save();
```

### PowerShell

```powershell
Open-OfficeExcel -Path .\Scores.xlsx {
    ExcelSheet 'Scores' {
        ExcelConditionalFormat -Range B2:B4 -DataBar
    }
}
```
