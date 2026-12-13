# OfficeIMO

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO)](https://www.nuget.org/packages/OfficeIMO)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO)

`OfficeIMO` is the one-reference package for documents in .NET: Word, Excel, PowerPoint, PDF and Markdown, the conversions between them, `OfficeConverter` for files and folders, and the document reader for search and AI ingestion. It runs without Microsoft Office.

## Install

```sh
dotnet add package OfficeIMO
```

To keep a dependency small, reference the individual [format packages](https://github.com/EvotecIT/OfficeIMO#packages) instead.

## Convert files

`OfficeConverter.Convert` picks the route from the file extensions and returns an `OfficeConversionReport`:

```csharp
using OfficeIMO;

OfficeConversionReport report = OfficeConverter.Convert("Sales.docx", "Sales.md",
    new OfficeConversionOptions { FileConflict = OfficeFileConflictPolicy.Replace });
foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Severity} {diagnostic.Code}: {diagnostic.Message}");
}
```

By default an existing output is not replaced; `FileConflict` changes that. `LossPolicy = OfficeLossPolicy.Fail` stops a conversion before it writes anything the target cannot carry. `OfficeConversionOptions.WordSave`, `ExcelSave`, `PowerPointSave` and `EpubSave` set native save options, such as passwords or an EPUB reader profile, on the output.

Conversion preserves the source appearance by default. To give a plain document a selected appearance, pass an explicit theme:

```csharp
OfficeConverter.Convert("Notes.md", "Notes.pdf", new OfficeConversionOptions {
    Theme = OfficeTheme.Boardroom
});
```

The common `Theme` option supports Word to PDF, HTML and native Word formats; Word 2003 XML and Flat OPC XML to Word; Markdown to Word, PDF and HTML; HTML to Word and PDF; and the registered Word/RTF, RTF/Word, RTF/PDF and RTF/HTML routes. Explicit adapter themes and authored HTML CSS take precedence. A route that cannot carry the theme rejects the request before writing output. In-memory folder batches accept themes; saved batch settings and resumable checkpoints reject them because their portable format does not store a theme.

## Convert a folder

```csharp
using OfficeIMO;

OfficeBatchReport batch = await OfficeConverter.ConvertBatchAsync(
    Directory.EnumerateFiles("Reports", "*.docx"),
    outputDirectory: "Pdf",
    target: OfficeDocumentFormat.Pdf,
    new OfficeBatchOptions { MaxParallelism = 4, ResumeFrom = "Pdf/.officeimo-batch.json" });

Console.WriteLine($"{batch.Summary.Completed} converted, {batch.Summary.Reused} already done, {batch.Summary.Failed} failed");
foreach (OfficeBatchItemReport item in batch.Items) {
    Console.WriteLine($"{item.Status} {item.InputPath} -> {item.OutputPath}");
}
```

With `ResumeFrom`, a rerun reuses verified outputs from the checkpoint and converts only what is missing; `RetryFailed` retries recorded failures. The checkpoint format and saved options are the same on every framework.

## Create documents and save them as PDF

```csharp
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

Sale[] sales = [new("North", 182_400m), new("South", 141_900m), new("West", 97_300m)];

using (var report = WordDocument.Create("Sales.docx")) {
    report.AddHeading("Quarterly sales", level: 1);
    report.AddTable(sales);
    report.AddChart(OfficeChartType.Column, OfficeChartData.From(sales, nameof(Sale.Region), nameof(Sale.Revenue)));
    report.Save();
    report.SaveAsPdf("Sales.pdf");
}

using (var book = ExcelDocument.Create("Sales.xlsx", new ExcelCreateOptions { Theme = OfficeTheme.Modern })) {
    book.AddSheet("Sales").AddTable(sales);
    book.Save();
    book.SaveAsPdf("Sales-workbook.pdf");
}

record Sale(string Region, decimal Revenue);
```

## Convert in memory

`To{Format}()` returns the target document model; the async form returns the model and its report together:

```csharp
using OfficeIMO;
using OfficeIMO.Markdown;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;

using MarkdownDocument source = MarkdownDocument.Parse("# Quarterly review\n\n- Revenue up 12%\n- Two open risks");
OfficeConversionResult<WordDocument> converted = await source.ToWordAsync();
using WordDocument word = converted.Value;
converted.Report.ThrowIfLoss();
word.Save("Review.docx");
```

## Render page images

Use a loaded document's `ToImage` for one surface, which returns an `OfficeImageExportResult` with encoded `Bytes`, dimensions and diagnostics, or `ToImages` for a batch, which returns a sequence of those results or streams them to a callback. `SaveAsImage` and `SaveAsImages` persist output and return conversion reports. The owning format's options inherit shared density, fonts, selection, limits and cancellation policies. [Image rendering](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.image-export.md) lists adapter packages and examples.

The package capability catalog describes available library routes; `OfficeConverter.Routes` lists the routes executable by `OfficeConverter` and registered adapters. Its single-file `Convert` operation does not turn an image route into a page directory or ZIP. Use the owning `SaveAsImages` API for page files.

## Inspect any document

```csharp
using OfficeIMO;

OfficeDocumentInfo info = OfficeDocument.Inspect("Review.docx", new OfficeInspectOptions { IncludeContent = false });
Console.WriteLine(info.Source);
```

## Before sharing

```csharp
using OfficeIMO;

OfficeDocumentInfo info = OfficeDocument.Inspect("Review.docx", new OfficeInspectOptions { IncludeContent = false, IncludeHiddenData = true });
foreach (OfficeHiddenDataFinding finding in info.HiddenData!.Findings) Console.WriteLine($"{finding.Kind} at {finding.Location}: {finding.Description}");

OfficeHiddenDataReport cleaned = OfficeDocument.RemoveHiddenData("Review.docx", "Review-shared.docx");
```

Use `OfficeDocument.InspectEntities(path)` to check a file before sharing it. Pass `OfficeIMO.Entities.EntityFinderOptions` to filter schemes or set a minimum confidence. Each finding gives the kind, scheme, confidence and a zero-based chunk index into `OfficeDocument.Inspect(path).Content.Chunks`. Start and length use UTF-16 units within that chunk. Page, slide and block numbers are included when available. The report omits matched values, file paths and source labels.

Check `Truncated` for reader errors or limits reached during reading or recognition. The search covers projected text within each chunk. An empty report cannot rule out identifiers in images, hidden data or text split across chunks.

`OfficeDocument.InspectHiddenData(path)` and `InspectHiddenData(bytes, fileName)` run only the format's hidden-data inspection, without loading the general readers, for JPEG, PNG, WebP, GIF, TIFF and PDF too. `IncludeHiddenData` reports what would leave with a Word, Excel, PowerPoint, Visio, OpenDocument or EPUB file: properties, comments, tracked changes, hidden content, image metadata and provenance such as Content Credentials. `RemoveHiddenData` writes a cleaned copy and never changes the input; provenance is kept unless `OfficeHiddenDataKind.Provenance` is selected, and a signed document is refused unless you pass `OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures`. `OfficeInspectOptions.Provenance` reports provenance alone without loading the document. See the [hidden data matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.hidden-data-support-matrix.md).

`OfficeIMO.Workflows` and `OfficeIMO.Workflows.IWork` add further routes, such as Apple iWork files, through `RegisterConversions()`.

## Learn more

- The [repository README](https://github.com/EvotecIT/OfficeIMO#readme) for the format map and package list, and the [conversion route catalog](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/conversion-routes.md) for each route's package, support level and limits.
- [Conversion guides](https://officeimo.com/docs/converters/) on officeimo.com and the [migration guide](https://github.com/EvotecIT/OfficeIMO/blob/master/MIGRATION.md).
- PowerShell: `Convert-OfficeDocument` in [PSWriteOffice](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/README.MD). Command line: `officeimo convert` with [OfficeIMO.Tool](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Tool/README.md).

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows, so .NET Framework applications get the same conversion routes.
- Dependencies: the Word, Excel, PowerPoint, PDF, Markdown and Reader packages and their converters.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 29 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
