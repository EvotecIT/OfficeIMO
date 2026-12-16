# OfficeIMO.Reporting.Html

Save Crystal, RDL and RDLC reports loaded with OfficeIMO.Reporting as HTML.

```sh
dotnet add package OfficeIMO.Reporting.Html
dotnet add package OfficeIMO.Reporting.Rdl
```

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);

var report = RdlReport.Load("RegionalSales.rdlc");
var filled = report.WithData(new ReportData(sales));
filled.SaveAsHtml("Sales.html");
filled.SaveAsHtml("Reading.html", new ReportHtmlExportOptions { Layout = ReportHtmlLayout.Responsive });
```

`Pages`, the default, keeps the printed pages. `Responsive` adapts to the window and leaves out page numbers and drawn lines. Both write one self-contained file.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for what renders today, parameters and the other formats.
