# OfficeIMO.Reporting.Excel

Save Crystal, RDL and RDLC reports loaded with OfficeIMO.Reporting as Excel workbooks.

```sh
dotnet add package OfficeIMO.Reporting.Excel
dotnet add package OfficeIMO.Reporting.Rdl
```

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);

var report = RdlReport.Load("RegionalSales.rdlc");
var filled = report.WithData(new ReportData(sales));
filled.SaveAsExcel("Rows.xlsx");
filled.SaveAsExcel("Pages.xlsx", new ReportExcelExportOptions { Layout = ReportExcelLayout.Pages });
```

`Data`, the default, writes the rows as typed tables. `Pages` writes one worksheet per report page with the printed layout.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for what renders today, parameters and the other formats.
