---
title: Formulas and Named Ranges
description: Write Excel formulas, define named ranges, calculate supported functions in .NET, and inventory formulas in existing workbooks with OfficeIMO.Excel.
order: 25
packages:
  - OfficeIMO.Excel
limits: "Formula calculation covers the supported function set; other functions are written unchanged and calculated by the spreadsheet application."
search_terms:
  - excel formula
  - calculate
  - formula evaluation
verified: 2026-11-14
---

Formulas are stored as Excel formulas, so Excel and other spreadsheet applications recalculate them on open. OfficeIMO.Excel can also calculate the functions it supports and cache the results, so readers that do not recalculate (search indexers, previews, `GetValue`) see the numbers.

## Write formulas

Write the formula text without the leading `=`.

### C#

<figure class="imo-docs-result"><a href="/images/docs/excel-formulas.webp" data-pf-media><img src="/images/docs/excel-formulas.webp" alt="A small invoice with line totals and a grand total" width="552" height="180" loading="lazy" decoding="async" /></a><figcaption><code>Calculate</code> stores the results, so viewers that do not calculate still show them.</figcaption></figure>

<!-- docs-picture: excel-formulas Invoice.xlsx -->
```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Invoice.xlsx", new ExcelCreateOptions { Theme = OfficeTheme.Modern });
ExcelSheet sheet = book.AddSheet("Invoice");

sheet.Range("A1:C4").Values(new object?[,] {
    { "Item", "Quantity", "Price" },
    { "Cable", 4, 12.50m },
    { "Switch", 1, 189.00m },
    { "Rack", 1, 420.00m },
});
sheet.Cell("D1").Value("Line total");
for (int row = 2; row <= 4; row++) {
    sheet.Cell(row, 4).Formula($"B{row}*C{row}");
}
sheet.Cell("C6").Value("Total");
sheet.Cell("D6").Formula("SUM(D2:D4)");
sheet.Range("C2:D6").NumberFormat("#,##0.00");
sheet.Range("A1:D1").Bold();
sheet.Range("C6:D6").Bold();
sheet.ColumnWidth(1, ExcelColumnWidth.Characters(16));
sheet.ColumnWidth(4, ExcelColumnWidth.Characters(14));

int calculated = book.Calculate();
Console.WriteLine($"{calculated} formulas calculated, total = {sheet.Cell("D6").GetValue()}");

book.Save();
```

When a workbook will be opened by Excel and you want every formula recalculated there, call `book.ConfigureFullCalculationOnOpen()` before saving.

### PowerShell

```powershell
New-OfficeExcel -Path .\Estimate.xlsx {
    ExcelSheet 'Estimate' {
        Set-OfficeExcelCell A1 'Servers'
        Set-OfficeExcelCell B1 42
        Set-OfficeExcelCell A2 'Cost per server'
        Set-OfficeExcelCell B2 1850 -NumberFormat '#,##0.00'
        Set-OfficeExcelCell A3 'Total'
        Set-OfficeExcelCell B3 -Formula 'B1*B2' -NumberFormat '#,##0.00'
    }
}
```

## Use named ranges

A defined name keeps formulas readable and survives rows being inserted above the referenced cell.

### C#

```csharp
using OfficeIMO.Excel;

using var book = ExcelDocument.Create("Pricing.xlsx");
ExcelSheet inputs = book.AddSheet("Inputs");
inputs.Cell("A1").Value("VAT rate");
inputs.Cell("B1").Value(0.23);
book.SetNamedRange("VatRate", "'Inputs'!$B$1");

ExcelSheet prices = book.AddSheet("Prices");
prices.Cell("A1").Value(100m);
prices.Cell("B1").Formula("A1*(1+VatRate)");

book.Save();
```

### PowerShell

```powershell
Open-OfficeExcel -Path .\Pricing.xlsx {
    ExcelSheet 'Inputs' {
        Set-OfficeExcelNamedRange VatRate 'B1' -Global
    }
}
Get-OfficeExcelNamedRange -Path .\Pricing.xlsx
```

## Inventory formulas in existing workbooks

Before changing a model, list its formulas, including volatile functions and external references.

### PowerShell

```powershell
Get-OfficeExcelFormula -Path .\Models\*.xlsx -Volatile | Format-Table SheetName, Address, Formula
Get-ChildItem -LiteralPath .\Models -Filter *.xlsx | Get-OfficeExcelFormula -External
```
