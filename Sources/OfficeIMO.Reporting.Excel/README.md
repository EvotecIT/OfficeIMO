# OfficeIMO.Reporting.Excel

Tabular and paginated workbook export for prepared OfficeIMO reports.

Add a reference to `OfficeIMO.Reporting.Excel` from your OfficeIMO package feed. Use the extension on a ReportResult compiled for this output. Review conversion diagnostics when allowing presentation differences.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;

result.SaveAsTabularXlsx("sales.xlsx");
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
