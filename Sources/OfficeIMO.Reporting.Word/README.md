# OfficeIMO.Reporting.Word

Save Crystal, RDL and RDLC reports loaded with OfficeIMO.Reporting as editable Word documents.

```sh
dotnet add package OfficeIMO.Reporting.Word
dotnet add package OfficeIMO.Reporting.Rdl
```

```csharp
using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Word;
using OfficeIMO.Reporting.Rdl;

var sales = new DataTable("Sales");
sales.Columns.Add("Region", typeof(string));
sales.Columns.Add("Amount", typeof(decimal));
sales.Rows.Add("North", 10m);

var report = RdlReport.Load("RegionalSales.rdlc");
var filled = report.WithData(new ReportData(sales));
filled.SaveAsWord("Sales.docx");
```

Word lays the text out again, so page breaks can move. The returned report lists anything left out, such as page numbers.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for what renders today, parameters and the other formats.
