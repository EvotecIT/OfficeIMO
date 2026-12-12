# OfficeIMO.Reporting.Csv

CSV export for prepared OfficeIMO report datasets.

From your application directory, reference the project in a sibling OfficeIMO checkout.

```sh
dotnet add reference ../OfficeIMO/Sources/OfficeIMO.Reporting.Csv/OfficeIMO.Reporting.Csv.csproj
```

Use the extension on a ReportResult compiled for this output. Review conversion diagnostics when allowing presentation differences.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Csv;

result.SaveAsCsv("Sales", "sales.csv");
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
