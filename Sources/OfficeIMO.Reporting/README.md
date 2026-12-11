# OfficeIMO.Reporting

Shared data binding, execution and pagination for OfficeIMO reports.

Add a reference to `OfficeIMO.Reporting` from your OfficeIMO package feed. Load a definition with OfficeIMO.Reporting.Crystal or OfficeIMO.Reporting.Rdl. Bind data and parameters in ReportRunOptions. Request all required formats before preparing a run. Reuse the result with the matching exporter packages.

```csharp
using OfficeIMO.Reporting;

var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx);
var result = plan.Prepare(options).Run();
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
