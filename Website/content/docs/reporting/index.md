---
title: "Render Crystal, RDL and RDLC reports"
description: "Load .rpt, .rdl and .rdlc reports in C# or PowerShell, supply your own rows, and save PDF, Excel, Word or HTML without a report server."
order: 54
verified: 2026-12-13
---

OfficeIMO reads paginated report files, fills them with rows you supply and saves the result. It needs no Crystal runtime, report server or Office installation, and it never runs the queries stored in a report.

## What renders today

Support is partial. Check your own reports before you plan around it.

| Format | Today |
| --- | --- |
| Crystal `.rpt` | Of the 280 reports we test with, 226 load with rows supplied by an application, 129 can be laid out as PDF and 93 render to PDF from the rows saved in the file, about a third. |
| RDL and RDLC | Text boxes, tables with groups and totals, page headers and footers, parameters, embedded pictures and simple expressions. Colours, borders, charts and custom code aren't supported. |

A report that uses something else stops with a code and its location. The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) lists the limits.

## Save a report in C#

```sh
dotnet add package OfficeIMO.Reporting.Rdl
dotnet add package OfficeIMO.Reporting.Pdf
```

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);
sales.Rows.Add("South", 7.5m);

var report = RdlReport.Load("RegionalSales.rdlc");
report.WithData(new ReportData(sales)).SaveAsPdf("RegionalSales.pdf");
```

The other output packages add `SaveAsExcel`, `SaveAsWord`, `SaveAsHtml`, `SaveAsRtf` and `SaveAsCsv` in the same shape. Each returns a report of the differences from the original layout.

## Save a report in PowerShell

```powershell
Install-Module PSWriteOffice

$sales = [pscustomobject]@{ Region = 'North'; Amount = 10 }, [pscustomobject]@{ Region = 'South'; Amount = 7.5 }
Export-OfficeReport -Path ./RegionalSales.rdlc -OutputPath ./Sales.pdf -Data $sales
```

The extension of `-OutputPath` selects the format: `pdf`, `xlsx`, `docx`, `html`, `rtf`, `csv`, `json` or `xml`. Use `-DataPath` to read the rows from a JSON file, and `-Parameter @{ Region = 'North' }` for report parameters.

<figure class="imo-docs-result"><a href="/downloads/showcase/workflows/reporting-monthly-sales/preview.png" data-pf-media><img src="/downloads/showcase/workflows/reporting-monthly-sales/preview.png" alt="A sales report grouped by region, with units and revenue, subtotals and a grand total" width="1123" height="1057" loading="lazy" decoding="async" /></a><figcaption>An RDL report filled with rows and a month. The <a href="/showcase/reporting-monthly-sales/">monthly sales example</a> has the report file and the code in C# and PowerShell.</figcaption></figure>

`Get-OfficeReportInfo` tells you which outputs a report supports without running it:

```powershell
Get-ChildItem ./Reports -Filter *.rdl | Get-OfficeReportInfo | Select-Object Path, OutputCodes
```

## Crystal reports and the format key

Crystal Reports encrypts most of what a `.rpt` file contains, its definition and its saved rows, with a 16-byte key. Most Crystal files are encrypted, so without the key OfficeIMO can't open them. The key belongs to the file format: it is the same for every report, and it isn't a password you chose. OfficeIMO doesn't include it, doesn't derive it and can't tell you what it is. You supply it as `FormatKey`, and OfficeIMO uses it only to decrypt the file in memory.

Without the key, loading an encrypted report stops with `CRYSTAL_FORMAT_KEY_REQUIRED`, and an inventory lists the file as `CRYSTAL_INVENTORY_PROTECTED_DEFINITION`. Reports that aren't encrypted load without it. Keep the key where you keep other secrets: out of source control, scripts and command history.

In C#, set `UseSavedData` to use the rows stored in the file:

```csharp
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Pdf;

byte[] key = File.ReadAllBytes("crystal-format.key"); // the 16 bytes you supply
var orders = CrystalReport.Load("Orders.rpt", new CrystalReportLoadOptions { FormatKey = key, UseSavedData = true });
orders.SaveAsPdf("Orders.pdf");
```

In PowerShell, export a whole folder:

```powershell
$key = [IO.File]::ReadAllBytes('./crystal-format.key')
Get-ChildItem ./Reports -Filter *.rpt | Export-OfficeReport -OutputDirectory ./Pdf -UseSavedData -FormatKey $key
```

## Command line and agents

The [`officeimo` tool](/docs/cli/extract-and-inspect/#inspect-and-export-reports) inspects and exports the same reports, and its MCP server gives agents the same two operations.
