---
title: "Building Excel Reports with Parallel Compute"
description: "Write 50,000 rows to an Excel worksheet in C# with OfficeIMO.Excel, set the threshold for parallel work and measure AutoFit on your data."
date: 2025-03-20
tags: [excel, performance, threading]
categories: [Tutorial, Deep Dive]
meta.author.name: "Przemyslaw Klys"
meta.author.url: https://github.com/PrzemyslawKlys
meta.schema.type: BlogPosting
---

When your reporting pipeline needs to fill a workbook with tens of thousands of rows, single-threaded cell writes can become a bottleneck. **OfficeIMO.Excel** includes a parallel compute layer that can use multiple cores for bulk-oriented workloads such as row writes and column AutoFit.

## The Problem with Large Workbooks

A typical financial report might contain tens of thousands of rows across multiple sheets. Writing each cell sequentially, formatting it, and then running AutoFit on every column does not always make good use of the hardware available on CI runners or application servers. Parallel execution is one way to reduce that bottleneck when the workbook shape is a good fit.

## Enabling Parallel Mode

Use the workbook’s `Execution` property to set the threshold and worker limit for parallel computation.

```csharp
using OfficeIMO.Excel;

using var workbook = ExcelDocument.Create("BigReport.xlsx");

workbook.Execution.MaxDegreeOfParallelism = Environment.ProcessorCount;
workbook.Execution.ParallelThreshold = 10_000;
```

In automatic mode the threshold helps keep small operations sequential. An operation can have its own threshold in `workbook.Execution.OperationThresholds`.

## Bulk Cell Writes

Prepare a rectangular array, then assign it to the matching range in one call.

```csharp
var sheet = workbook.AddSheet("Sales");

// Build the data
var data = new object[50_000, 5];
for (int r = 0; r < 50_000; r++)
{
    data[r, 0] = $"SKU-{r:D6}";
    data[r, 1] = Random.Shared.Next(1, 500);
    data[r, 2] = Math.Round(Random.Shared.NextDouble() * 99.99, 2);
    data[r, 3] = (int)data[r, 1] * (double)data[r, 2];
    data[r, 4] = DateTime.Today.AddDays(-Random.Shared.Next(0, 365));
}

sheet.Range("A1:E1").Values(new object[,] { { "SKU", "Quantity", "Unit Price", "Total", "Date" } });
sheet.Range("A2:E50001").Values(data);
```

The array starts at index zero. The first worksheet row contains the headers, so the data starts at A2.

## Parallel AutoFit

Column width calculation measures cell content. The workbook execution policy controls when it can run in parallel.

```csharp
sheet.AutoFitColumns();
```

The exact benefit depends on the number of rows, the width of the sheet, the host machine, and the fonts involved in width calculation.

## What To Measure

The benefit of parallel mode depends on workbook shape, formula density, formatting work, and the number of cores available. In practice, the biggest wins usually show up when you:

- write large rectangular datasets
- run `AutoFitColumns()` across wide or busy sheets
- generate several independent sheets in one job

Treat the feature as something to benchmark on your own workload rather than assuming one universal speedup number.

## Thread Safety Notes

Keep changes to a shared workbook on one thread. You can prepare independent arrays in parallel, then apply them in order.

```csharp
var months = new[] { "January", "February", "March" };
var reports = months.AsParallel().AsOrdered()
    .Select(month => (Month: month, Data: new object[,] { { "Period", month } }))
    .ToArray();

foreach (var report in reports) {
    var page = workbook.AddSheet(report.Month);
    page.Range("A1:B1").Values(report.Data);
    page.AutoFitColumns();
}
```

## Conclusion

Parallel compute in OfficeIMO.Excel can help when your report generation workload is large enough to benefit from partitioning. Enable it, test it against your real workbook shapes, and keep the sequential path as the baseline for comparison.

## Continue with

- [OfficeIMO.Excel](/products/excel/) for the package overview and supported workflow surface.
- [Excel documentation](/docs/excel/) for sheets, tables, formulas, and formatting patterns.
- [Tables and ranges guide](/docs/excel/tables-ranges/) for more structured workbook layouts.
- [Benchmarks](/benchmarks/) for the current site-wide benchmark summary and caveats.
