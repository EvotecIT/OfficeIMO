# OfficeIMO.Reporting.Pdf

PDF and page image export for paginated OfficeIMO reports.

Add a reference to `OfficeIMO.Reporting.Pdf` from your OfficeIMO package feed. Use the extension on a ReportResult compiled for this output. Review conversion diagnostics when allowing presentation differences.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;

result.SaveAsPdf("sales.pdf");
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
