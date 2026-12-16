# OfficeIMO.Reporting.Csv

Save Crystal, RDL and RDLC reports loaded with OfficeIMO.Reporting as CSV files.

```sh
dotnet add package OfficeIMO.Reporting.Csv
dotnet add package OfficeIMO.Reporting.Rdl
```

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);

var report = RdlReport.Load("RegionalSales.rdlc");
var filled = report.WithData(new ReportData(sales));
filled.SaveAsCsv("Sales.csv");
```

The file holds the rows after the report has filtered and sorted them. Set `ReportCsvExportOptions.DatasetName` when the report has several datasets.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for what renders today, parameters and the other formats.
