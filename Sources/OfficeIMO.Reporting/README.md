# OfficeIMO.Reporting

Shared data binding, execution and pagination for OfficeIMO reports.

From your application directory, reference the project in a sibling OfficeIMO checkout.

```sh
dotnet add reference ../OfficeIMO/Sources/OfficeIMO.Reporting/OfficeIMO.Reporting.csproj
```

Load a definition with OfficeIMO.Reporting.Crystal or OfficeIMO.Reporting.Rdl. Bind data and parameters in ReportRunOptions. Request all required formats before preparing a run. Reuse the result with the matching exporter packages.

```csharp
using OfficeIMO.Reporting;

var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx);
var result = plan.Prepare(options).Run();
```

For evaluated Access pages, use [AccessReportWorkflow.Prepare](../OfficeIMO.Workflows/README.md#export-an-access-report). Access supplies the pagination and evaluated values. The result supports PDF, PNG and fixed HTML with the original page geometry. Dataset and flow exports require a report run with those outputs.

## Bind typed rows

Use the report's dataset name. A supplied map must cover every input column. Without a map the definition selects matching public properties or dictionary keys. For an untrusted template, project only the fields you intend to share.

```csharp
var records = new[] { new { Location = "North", Total = 37.5m } };
var map = new Dictionary<string, string> { ["Region"] = "Location", ["Amount"] = "Total" };
using var table = definition.CreateDataTable("Sales", records, map);
var bindings = new ReportRunOptions();
bindings.SetData("Sales", table);
var run = definition.Compile(ReportOutputs.TabularXlsx).Prepare(bindings).Run();
using var snapshot = run.CopyData("Sales");
```

`SetData(DataSet)` uses table names. During child binding, call `request.CreateDataTable()` on the subreport request to get the input schema for that invocation. The resolver supplies the rows. Preparation snapshots them before rendering.

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
