# OfficeIMO.Reporting.Crystal

Native Crystal report input for OfficeIMO reporting.

Add a reference to `OfficeIMO.Reporting.Crystal` from your OfficeIMO package feed. Supply a 16-byte key for protected content. OfficeIMO has no built-in format key. Omit the saved-data flag to bind your own rows with `ReportRunOptions.SetData`. Use `definition.CreateDataTable("Records")` for the expected schema. No database is opened.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;

var definition = CrystalReportImport.Load("orders.rpt", new CrystalReportOptions { FormatKey = callerKey }, useSavedData: true);
var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions()).Run();
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
