# OfficeIMO.Reporting

Load a Crystal Reports `.rpt`, RDL or RDLC file, give it rows, and save it as PDF, Excel, Word, HTML, RTF, CSV, JSON, XML or page images. No Crystal runtime, report server or Office installation is needed, and the report's own queries never run.

## What works today

Support is partial, so try your own reports before you plan around it.

- **Crystal.** Check the definition, row binding and output separately. The support matrix distinguishes historical qualification from current tests. Rendering is not compared with Crystal unless a producer reference is identified.
- **RDL and RDLC.** Text boxes, tables with groups and totals, page headers and footers, parameters, embedded pictures and simple expressions work. Styling is limited to font size, so most reports designed with colours and borders don't load for page output yet.
- **Unsupported reports say so.** A feature outside the supported set stops the export with a code and its location instead of printing a page with something missing. Rows can often still be exported to Excel or CSV.

The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) lists every profile, limit and measurement.

## Install

Add the package for your report format and one for each output:

```sh
dotnet add package OfficeIMO.Reporting.Rdl
dotnet add package OfficeIMO.Reporting.Pdf
```

| Package | Adds |
| --- | --- |
| `OfficeIMO.Reporting` | Shared engine, rows and parameters, JSON and XML output, report inventory |
| `OfficeIMO.Reporting.Crystal` | `CrystalReport.Load` for `.rpt` files |
| `OfficeIMO.Reporting.Rdl` | `RdlReport.Load` for `.rdl` and `.rdlc` files, and `SaveAsRdl` |
| `OfficeIMO.Reporting.Pdf` | `SaveAsPdf`, `SaveAsImages`, `ToImages` |
| `OfficeIMO.Reporting.Excel` | `SaveAsExcel` |
| `OfficeIMO.Reporting.Word` | `SaveAsWord` |
| `OfficeIMO.Reporting.Html` | `SaveAsHtml` |
| `OfficeIMO.Reporting.Rtf` | `SaveAsRtf` |
| `OfficeIMO.Reporting.Csv` | `SaveAsCsv` |

## Save a report

Load the report, then save it with its rows:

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

Rows are attached with `WithData`, which returns the report to save. Saving several formats from it lays the pages out once:

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

var report = RdlReport.Load("RegionalSales.rdlc");
using var sales = report.CreateDataTable("Sales"); // empty table with the report's columns; add your rows

var filled = report.WithData(new ReportData(sales));
filled.SaveAsPdf("RegionalSales.pdf");
filled.SaveAsExcel("Rows.xlsx");
filled.SaveAsExcel("Pages.xlsx", options: new ReportExcelExportOptions { Layout = ReportExcelLayout.Pages });
filled.SaveAsHtml("RegionalSales.html", options: new ReportHtmlExportOptions { Layout = ReportHtmlLayout.Responsive });
```

Every save has an async form and a stream overload, and returns an `OfficeConversionReport` that lists the differences from the original layout. Set `LossPolicy = OfficeLossPolicy.Fail` in the options to stop instead.

## Rows and parameters

`ReportData` holds everything one run needs. A report with several datasets takes one table per dataset name:

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

var report = RdlReport.Load("RegionalSales.rdlc");
using var sales = report.CreateDataTable("Sales"); // empty table with the report's columns; add your rows

var data = new ReportData { PrintDate = DateTimeOffset.Now, TimeZone = TimeZoneInfo.Local };
data.Tables["Sales"] = sales;

foreach (var parameter in report.Parameters) {
    Console.WriteLine($"{parameter.Name} ({parameter.ValueType.Name}), optional: {parameter.IsOptional}");
}
if (report.Parameters.Any(parameter => parameter.Name == "Region")) data.Parameters.Set("Region", "North");
report.WithData(data).SaveAsPdf("RegionalSales.pdf");
```

A parameter can be left out when it accepts no value, has a default, or isn't used by the layout. A missing, unknown or invalid value stops the export with a `REPORT_PARAMETER_...` code.

Objects and dictionaries become rows with `CreateDataTable`. Pass a map when your names differ from the report's:

```csharp
using OfficeIMO.Reporting.Rdl;

var report = RdlReport.Load("RegionalSales.rdlc");
var records = new[] { new { Location = "North", Total = 37.5m } };
var names = new Dictionary<string, string> { ["Region"] = "Location", ["Amount"] = "Total" };
using var table = report.CreateDataTable("Sales", records, names);
```

The map has to cover every column. For a report you don't trust, map only the values you intend to share.

Text uses the invariant culture unless you set `Culture` in the output options, and times use UTC unless you set `TimeZone`. A report that prints its date needs `PrintDate`. `MaxPages`, `MaxRows`, `MaxCells` and `MaxWork` bound a run.

## Read rows from an approved database

`WithDatabaseAsync` asks the host to approve one generated query and supply a new, closed ADO.NET connection for it. No provider is installed by the package. The generated SQL suits SQL Server, PostgreSQL, SQLite and MySQL with `ANSI_QUOTES`. Oracle, ODBC and OLE DB providers are not supported. Loading, inspecting and saving stay offline.

For example, this host accepts one known projection, from one table, with no filter parameters. Supply a factory for a dedicated read-only connection. A different field or table causes the callback to decline.

```csharp
using System.Data.Common;
using OfficeIMO.Reporting;

static Task<ReportDocument> ReadStockAsync(ReportDocument report, Func<DbConnection> connect, CancellationToken token) {
    var tables = new Dictionary<string, string> { ["Items"] = "Inventory" };
    const string allowed = "SELECT \"Items\".\"Code\" AS \"Items.Code\", \"Items\".\"Label\" AS \"Items.Label\" "
        + "FROM \"Inventory\" AS \"Items\"";
    var source = new ReportDatabase(tables, (query, _) => Task.FromResult(
        query.Dataset == "Records" && query.CommandText == allowed && query.Parameters.Count == 0 ? connect() : null));
    return report.WithDatabaseAsync(source, cancellationToken: token);
}
```

The returned report owns a snapshot. Calling `ToDataTable`, counting pages and saving it use that snapshot. To refresh, call `WithDatabaseAsync` on the original report. Supply prompts and limits in a `ReportData` without tables. The host checks both SQL and parameter values before returning a connection. Parameter values can be sensitive.

The host names each table and any integer equality joins. A join such as `new ReportDatabaseJoin("Items.Code", "Lookup.RefId", leftOuter: true)` retains unmatched Items rows and supplies nulls on the right. Without `leftOuter` it is an inner join. Only set `uniqueOrderField` for a non-null integer field guaranteed unique after all joins. This orders the source rows and lets the engine move equivalent filters to the database. The engine rechecks the selection locally.

## Check a folder of reports

`ReportInventory` reads definitions without running them and tells you which outputs each report supports:

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Rdl;

var inventory = ReportInventory.Scan("Reports", new ReportInventoryOptions {
    Recurse = true,
    Formats = [RdlReport.Format]
});
foreach (var entry in inventory.Entries) {
    Console.WriteLine($"{entry.RelativePath}: {entry.Finding?.Code ?? entry.Readiness[ReportOutputs.Pdf].Code}");
}
inventory.SaveAsHtml("inventory.html");
```

Add `CrystalReport.Format`, or `CrystalReport.CreateFormat(options)` with your format key, to include `.rpt` files.

For Crystal name searches and comparisons, see [Compare two reports or search a folder](../OfficeIMO.Reporting.Crystal/README.md#compare-two-reports-or-search-a-folder). Each search result includes a relative path, matching declarations and references, and blockers by operation. Search and comparison do not load saved rows or contact a database.

## PowerShell and the command line

The PSWriteOffice module and the `officeimo` tool use the same engine:

```powershell
$sales = [pscustomobject]@{ Region = 'North'; Amount = 10 }, [pscustomobject]@{ Region = 'South'; Amount = 7.5 }
Export-OfficeReport -Path ./RegionalSales.rdlc -OutputPath ./Sales.pdf -Data $sales
Get-OfficeReportInfo -Directory ./Reports -Find Orders -Recurse
(Get-OfficeReportInfo ./Before.rpt -CompareWith ./After.rpt).Changes
```

```sh
officeimo report export RegionalSales.rdlc sales.pdf --data sales.json
officeimo report inspect Reports --find Orders --recurse
officeimo report inspect Before.rpt --compare After.rpt
```
