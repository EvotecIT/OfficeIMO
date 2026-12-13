# OfficeIMO.Reporting.Rdl

First-party import and export of RDL and RDLC report definitions.

From your application directory, reference the project in a sibling OfficeIMO checkout.

```sh
dotnet add reference ../OfficeIMO/Sources/OfficeIMO.Reporting.Rdl/OfficeIMO.Reporting.Rdl.csproj
```

Supply the Sales DataTable from your application. Connection strings and report commands are inert.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Rdl;

var definition = RdlReport.Load("RegionalSales.rdlc");
var options = new ReportRunOptions();
options.SetData("Sales", sales);
var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
```

The scoped aggregate subset includes `Sum`, `Avg`, `Min`, `Max`, `Count`, `CountDistinct`, `CountRows`, `First` and `Last`. Supported textboxes can grow with their content. A dynamic row member with `KeepTogether` moves to a fresh page if the complete group fits there. Oversized groups continue by row. Compile the requested outputs before accepting a definition.

A detail row can sort on one field in ascending or descending order. Sorting applies within the containing group. Equal keys keep their input order, and blanks sort before values in ascending order. Text uses the run culture and ignores case. Supply one scalar type per sort field. Saving the definition to RDL or exchanging it as JSON preserves the sort. Multiple sort keys leave the data outputs available but prevent page rendering.

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
