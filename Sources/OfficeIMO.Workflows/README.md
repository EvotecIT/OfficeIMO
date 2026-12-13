# OfficeIMO.Workflows

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Workflows)](https://www.nuget.org/packages/OfficeIMO.Workflows)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Workflows?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Workflows)

Run document jobs end to end in .NET: convert, print, assemble, protect, sign, redact and publish, with typed requests, limits, cancellation, conflict policies, atomic local output and validation of what was written. Writes through a storage provider can end `Unconfirmed` and can't guarantee atomic replacement or rollback. `OfficeIMO.Workflows` composes OfficeIMO's own engines and adds no document engine of its own, so Studio, the `officeimo` CLI, PSWriteOffice and your own services share the same job contract.

## Inspect a report definition

```csharp
var report = OfficeIMO.Workflows.OfficeReportInspection.Inspect("RegionalSales.rdlc");
Console.WriteLine(report.OutputCodes["Pdf"]);
```

This checks local RPT, RDL and RDLC inputs without running the report. Protected definitions return a finding. Use [OfficeIMO.Reporting](../OfficeIMO.Reporting/README.md) for programmatic data binding.

## Export a local report

Supply a local RDL or RDLC and a UTF-8 JSON file with one row array per dataset. Use exact field names and scalar values. Include every field, using `null` for a missing value. Use plain decimal notation without exponents. Duplicate, unknown and missing fields are rejected.

```json
{"datasets":{"Sales":[{"Region":"North","Amount":37.5},{"Region":"South","Amount":7.5}]}}
```

```csharp
var result = OfficeIMO.Workflows.OfficeReportExport.Export("RegionalSales.rdlc", "sales.json", "sales.pdf");
Console.WriteLine(result.PageCount);
```

A new `.xlsx` destination produces a worksheet per page. Existing files are refused. The local workflow caps JSON at 8 MiB, input at 25,000 rows and 250,000 cells, execution at 1,000,000 work units and output at 250 pages. It never runs a query. Use `Prepare` and `SaveAsync` to export a prepared preview without reopening the data file.

## Install

```sh
dotnet add package OfficeIMO.Workflows
```

## Quick start

```csharp
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();
OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "docx-pdf",
    InputPath = "report.docx",
    OutputPath = "report.pdf",
    FileConflict = OfficeFileConflictPolicy.Replace
});

if (!result.Succeeded) throw new InvalidOperationException(result.Summary);
```

Conversions run in process through the OfficeIMO format packages; no office suite or converter is launched.

## What it does

- **Convert** single files and batches, with saved, versioned job definitions that Studio, the CLI and PSWriteOffice run the same way, run reports and optional checkpoints to resume.
- **Print** any convertible document to installed or IPP printers on Windows, macOS and Linux, with sheet layout, preview, finishing, quality and media-type options, authenticated and pinned `ipps://` printers, and job and printer status tracking.
- **PDF jobs**: protected or unencrypted copies, PDF/A conversion, page extraction and splitting, certificate-signed copies, form value review and redaction with review.
- **Book publishing**: import DOCX, Markdown, HTML, TXT, RTF and ODT into reflowable EPUB, or capture static web articles with `WebArticleEpubCapture`. Export EPUB to static HTML or editable DOCX with fidelity diagnostics. Book projects also support EPUB and PDF editions, delivery bundles, offline KDP delivery and ONIX bibliographic export. See the [web article capture guide](../../Docs/officeimo.workflows-guide.md#web-articles-to-epub).
- **Evidence and dossiers** from email conversations, and invoice inspection, conversion and rendering.
- **Project reports** and table exchange for Microsoft Project files.
- **Scans and images**: review OCR before publication, save prepared scan copies, inspect concealed text in raster images and optimize embedded Word images.
- **Providers**: read and write through provider-backed inputs, outputs and folders, such as cloud drives, with membership checks before publication.
- **Provenance**: inspect and remove Content Credentials and other provenance carriers.
- **Apple iWork** routes through the opt-in [OfficeIMO.Workflows.IWork](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows.IWork/README.md).

The [Workflows guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md) shows each of these with examples.

## Access databases

Use the `mdb-accdb` and `accdb-mdb` conversion routes for [qualified Jet 4 and ACE 12 tables](../OfficeIMO.Access/SUPPORT.md#mdb-and-accdb-feature-assessment).
Both routes require lossless conversion and a new file. The runner reopens the staged database and scans its rows before publishing.
Use the native `AccessDocument.AssessSave` method to review rejected features or permitted omissions.

```csharp
using OfficeIMO.Access;
using OfficeIMO.Workflows;

using var source = AccessDocument.Load("customers.accdb");
var export = AccessDataWorkflow.ExportTable(source, "Customers", "customers.csv", maxRows: 10000);
Console.WriteLine(export.RowsWritten);
```

Choose a CSV or XLSX destination for a scalar table. CSV escapes formula-like text and represents null and empty text as blank fields.
For a table with attachments, call `AccessDataWorkflow.ExportAttachments(source, "Customers", "Files", "customer-files")`.
The directory must be new. The result maps generated names to the stored file metadata.

### Export an Access report

Use `AccessReportWorkflow.Prepare` to capture [paginated Access report pages](../OfficeIMO.Access/README.md) once. The returned `ReportResult` supports PDF, fixed HTML and PNG exports after the database has closed. It keeps paper dimensions, margins, clipping, page numbers and control positions. It contains no datasets or editable report definition.

Reference `OfficeIMO.Reporting.Html` for `SaveAsFixedHtml`. Supply a regular TrueType font that you have permission to embed for PDF and raster output. Fixed HTML uses inline SVG and requests that family on the viewer’s system. Printing at the intended size requires a browser that supports named CSS pages.

```csharp
using OfficeIMO.Access;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Workflows;
using System.Globalization;

using var source = AccessDocument.Load("inventory.accdb");
var plan = source.Reports["StockSummary"].PrepareReport();
var rows = new[] {
    new AccessRowValues { ["Item"] = "Paper", ["Units"] = 12 },
    new AccessRowValues { ["Item"] = "Ink", ["Units"] = 3 }
};
var paper = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360);
var pages = plan.Paginate("Stock", rows, CultureInfo.InvariantCulture,
    new DateTime(2025, 1, 23), paper);
var font = PdfEmbeddedFontFamily.FromFiles("Arial", "arial.ttf");
var result = AccessReportWorkflow.Prepare(pages, font, maxPages: 100);
result.SaveAsPdf("StockSummary.pdf");
result.SaveAsFixedHtml("StockSummary.html");
result.SavePageAsPng(1, "StockSummary.png", dpi: 144);
```

The example expects a report bound to `Stock` with `Item` and `Units` fields. Supply filtered and ordered rows for the report. Access events, macros and saved queries stay inert. Composition consumes the page sequence once and rejects empty input or a page count above `maxPages` before returning a document. Pass a cancellation token to `Paginate` and your chosen export method to cancel either step.

Preparation defaults to 1,000 pages and accepts up to 100,000 controls and four million characters in string values across the report. `Prepare`, `CreatePdf` and `ToFixedHtml` each accept up to 64 MiB of embedded PNG data per report. Every placement counts, including repeated logos. Split larger reports into batches before export. To work directly with a PDF document use `AccessReportWorkflow.CreatePdf`. To generate an HTML string with each page’s default font use `AccessReportWorkflow.ToFixedHtml`.

For batch image export, supply a list of paginated pages and register the report font. A scale of 1 produces 96 dpi. The example uses 144 dpi and limits the input to 100 pages before writing any files.

```csharp
var imagePages = plan.Paginate("Stock", rows, CultureInfo.InvariantCulture,
    new DateTime(2025, 1, 23), paper).Take(101).ToArray();
if (imagePages.Length > 100) throw new InvalidOperationException("Report exceeds 100 pages.");

var images = new AccessReportImageOptions { Scale = 1.5, MaxOutputs = 100 };
images.Fonts.Add("Arial", File.ReadAllBytes("arial.ttf"));
var report = AccessReportWorkflow.SaveAsImages(imagePages, "StockSummary", images);
Console.WriteLine(report.ItemsWritten);
```

`AccessReportImageOptions` defaults to PNG and rejects lossy substitutions. `PageSelector` uses one-based positions in the supplied list and preserves repeats. `ToImages` returns encoded images or delivers each to a consumer. `SaveAsImages` writes individual files and returns a conversion report. Both offer asynchronous overloads. A failure or cancellation can leave previously delivered images or saved files in place.

## Print a document

```csharp
using OfficeIMO.Workflows;

var printers = new PrintService();
PrintResult printed = await printers.PrintAsync(new PrintRequest {
    Layout = new PrintPlanRequest { InputPath = "proposal.docx", PagesPerSheet = 2 },
    UsePrinterPaper = true,
    Delivery = new PrintDeliveryOptions { PrinterName = "ipp://printer.local/ipp/print", Duplex = PrintDuplex.LongEdge }
});
```

For a caller-owned stream, choose the configured default printer and keep the acceptance receipt. A missing default returns `null`.

```csharp
var printer = await printers.GetDefaultPrinterAsync()
    ?? throw new InvalidOperationException("Choose a printer.");
using var input = File.OpenRead("invoice.pdf");
var request = PrintRequest.FromPdf(input, printer.Name);
request.Delivery.Duplex = PrintDuplex.LongEdge;
var prepared = await printers.PrepareAsync(request);
var check = await prepared.PreflightAsync();
if (check.CanSubmit) {
    var result = await prepared.SubmitAsync();
    var state = await printers.WaitForJobAsync(result.Submission, TimeSpan.FromMinutes(2));
    Console.WriteLine(state.State);
}
```

Use `FromFile` for paths, `FromImage` for a PNG or JPEG stream, `FromText` for plain text and `FromDocument` for an open PDF, Word document, Excel workbook or PowerPoint presentation. For other document streams, pass the format explicitly, for example `PrintRequest.FromStream(input, OfficeDocumentFormat.Word, printer.Name)`. Each factory returns a configurable `PrintRequest`. The [print section of the guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#print-a-document) covers composing, previewing, job options, authentication and tracking jobs and printer state.

## Limits

Each job validates its output before publishing it and reports what a conversion couldn't carry. Route coverage follows the [conversion route catalog](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/conversion-routes.md), and the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md) lists the workflow operations.

## Learn more

- [Workflows docs](https://officeimo.com/docs/workflows/) on officeimo.com and the [Workflows guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md).
- [OfficeIMO Studio](https://officeimo.com/studio/), the `officeimo` CLI ([OfficeIMO.Tool](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Tool/README.md)) and [PSWriteOffice](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/README.MD) run these workflows.

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: the OfficeIMO format, conversion and PDF packages it orchestrates.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 1 | 0 | 0 | 0 | 0 | 0 |
| Read | 1 | 0 | 0 | 0 | 0 | 0 |
| Edit | 1 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 1 | 0 | 0 | 0 | 0 | 0 |
| Validate | 0 | 1 | 0 | 0 | 0 | 0 |
| Convert | 0 | 44 | 0 | 0 | 0 | 0 |
| Export | 3 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Workflows` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
