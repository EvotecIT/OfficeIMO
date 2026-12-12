# OfficeIMO.Reporting.Excel

Tabular and paginated workbook export for prepared OfficeIMO reports.

From your application directory, reference the project in a sibling OfficeIMO checkout.

```sh
dotnet add reference ../OfficeIMO/Sources/OfficeIMO.Reporting.Excel/OfficeIMO.Reporting.Excel.csproj
```

Use the extension on a ReportResult compiled for this output. Review conversion diagnostics when allowing presentation differences.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;

result.SaveAsTabularXlsx("sales.xlsx");
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
