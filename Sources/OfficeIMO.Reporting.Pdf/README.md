# OfficeIMO.Reporting.Pdf

Save Crystal, RDL and RDLC reports loaded with OfficeIMO.Reporting as PDF files and page images.

```sh
dotnet add package OfficeIMO.Reporting.Pdf
dotnet add package OfficeIMO.Reporting.Rdl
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

var report = RdlReport.Load("RegionalSales.rdlc");
var filled = report.WithData(new ReportData(sales));
filled.SaveAsPdf("Sales.pdf");
filled.SaveAsImages("Pages", new ReportImageExportOptions { Scale = 2 });
```

`SaveAsImages` writes one PNG per page, and `ToImages` returns them in memory. Both use the same pages as the PDF.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for what renders today, parameters and the other formats.
