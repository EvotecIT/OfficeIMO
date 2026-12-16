# OfficeIMO.Reporting.Rdl

Load RDL and RDLC reports in .NET, fill them with your own rows, and save them with the OfficeIMO.Reporting output packages. Connection strings and queries in the report are ignored.

## What works today

| Area | Reads | Doesn't read |
| --- | --- | --- |
| Definitions | RDL and RDLC from the 2008, 2010 and 2016 schemas | Custom code, report variables, subreports |
| Layout | Text boxes, tables with nested groups, page headers and footers, embedded pictures with `Fit` or `FitProportional` sizing | Charts, gauges, lines, rectangles, column groups, external or database pictures |
| Text | Font size and text that grows, in black Arial | Colours, borders, bold, alignment, number formats on a text box |
| Expressions | Fields, aggregates with a scope, `Parameters`, `&`, comparisons, `And`, `Or`, `Not`, `IIf`, `IsNothing`, `CStr`, `Join` and `Format` with a .NET pattern, `Globals!ExecutionTime`, and `Globals!PageNumber` and `TotalPages` in headers and footers | Arithmetic, date functions, `ReportItems`, `Code` |
| Parameters | Types, defaults, allowed values and multiple values | Defaults and allowed values that come from a query |

An unsupported feature stops page output with `RDL_UNSUPPORTED` and its line in the file. The rows can still be saved as Excel data, CSV, JSON or XML.

## Install

```sh
dotnet add package OfficeIMO.Reporting.Rdl
dotnet add package OfficeIMO.Reporting.Pdf
```

## Save a report

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);

var report = RdlReport.Load("RegionalSales.rdlc");
report.WithData(new ReportData(sales)).SaveAsPdf("RegionalSales.pdf");
```

`RdlReportLoadOptions.UntrustedDefaults` lowers the size limit for reports you don't control.

## Parameters

Set values by name in `ReportData.Parameters`. Use an array for a parameter that accepts several values:

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

var report = RdlReport.Load("RegionalSales.rdlc");
using var sales = report.CreateDataTable("Sales"); // empty table with the report's columns; add your rows

var data = new ReportData(sales);
foreach (var parameter in report.Parameters.Where(parameter => !parameter.IsOptional)) {
    data.Parameters.Set(parameter.Name, parameter.ValueType == typeof(string) ? "North" : Activator.CreateInstance(parameter.ValueType));
}
report.WithData(data).SaveAsPdf("RegionalSales.pdf");
```

A default or a list of allowed values that comes from a query can't be read, because no query runs. Supply the value; it isn't checked against the missing list. A parameter that only feeds a query is optional, since you supply the rows.

## Headers, footers and groups

- `PrintOnFirstPage` and `PrintOnLastPage` work in reports with one section. A page without its header or footer keeps the empty space.
- `Globals!ExecutionTime` prints `ReportData.PrintDate`.
- `KeepTogether` on a row group moves the whole group to a new page when it fits there. A longer group continues row by row.
- Detail rows can sort on one field. Equal values keep their order, blanks come first, and text ignores case.

## Save as RDL

`SaveAsRdl` writes a loaded report back as RDL, and turns a supported Crystal report into one:

```csharp
using OfficeIMO.Reporting.Rdl;

var report = RdlReport.Load("RegionalSales.rdlc");
report.SaveAsRdl("Copy.rdl");
```

The returned `OfficeConversionReport` lists what couldn't be carried over. Set `RdlExportOptions.Package` to write a Crystal report and its subreports as one ZIP archive.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for rows, options and the other formats, and the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for measurements.
