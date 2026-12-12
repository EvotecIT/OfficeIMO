# OfficeIMO.Reporting.Rdl

First-party import and export of RDL and RDLC report definitions.

Add a reference to `OfficeIMO.Reporting.Rdl` from your OfficeIMO package feed. Supply the Sales DataTable from your application. Connection strings and report commands are inert.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Rdl;

var definition = RdlReport.Load("RegionalSales.rdlc");
var options = new ReportRunOptions();
options.SetData("Sales", sales);
var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
```

The scoped aggregate subset includes `Sum`, `Avg`, `Min`, `Max`, `Count`, `CountDistinct`, `CountRows`, `First` and `Last`. Supported textboxes can grow with their content. A dynamic row member with `KeepTogether` moves to a fresh page if the complete group fits there. Oversized groups continue by row. Compile the requested outputs before accepting a definition.

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
