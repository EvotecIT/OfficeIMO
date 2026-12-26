# OfficeIMO.Workflows

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Workflows)](https://www.nuget.org/packages/OfficeIMO.Workflows)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Workflows?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Workflows)

Run document jobs end to end in .NET: convert, print, assemble, protect, sign, redact and publish, with typed requests, limits, cancellation, conflict policies, atomic local output and validation of what was written. Writes through a storage provider can end `Unconfirmed` and can't guarantee atomic replacement or rollback. `OfficeIMO.Workflows` composes OfficeIMO's own engines and adds no document engine of its own, so Studio, the `officeimo` CLI, PSWriteOffice and your own services share the same job contract.

## Install

```sh
dotnet add package OfficeIMO.Workflows
```

## Quick start

```csharp
using OfficeIMO;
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
- **Print** Word, Excel, PowerPoint, HTML, Markdown and every other format OfficeIMO converts to PDF, through [OfficeIMO.Printing](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Printing/README.md).
- **PDF jobs**: protected or unencrypted copies, PDF/A conversion, page extraction and splitting, certificate-signed copies, form value review and redaction with review.
- **Book publishing**: import DOCX, Markdown, HTML, TXT, RTF and ODT into reflowable EPUB, or capture static web articles with `WebArticleEpubCapture`. Export EPUB to static HTML or editable DOCX with fidelity diagnostics. Book projects also support EPUB and PDF editions, delivery bundles, offline KDP delivery and ONIX bibliographic export. See the [web article capture guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#web-articles-to-epub).
- **Evidence and dossiers** from email conversations, and invoice inspection, conversion and rendering.
- **Project reports** and table exchange for Microsoft Project files.
- **Scans and images**: review OCR before publication, save prepared scan copies, inspect concealed text in raster images and optimize embedded Word images.
- **Providers**: read and write through provider-backed inputs, outputs and folders, such as cloud drives, with membership checks before publication.
- **Provenance**: inspect and remove Content Credentials and other provenance carriers.
- **Apple iWork**: convert Pages, Numbers and Keynote files to Word, Excel, PowerPoint and PDF. The [guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#apple-iwork-files) shows the acceptance settings for files that can only be converted in part.

The [Workflows guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md) shows each of these with examples.

## Export a report

`OfficeConverter` saves a Crystal `.rpt`, RDL or RDLC file as PDF, XLSX, DOCX, HTML, RTF, CSV, JSON or XML once `OfficeWorkflow.RegisterConversions()` has run. The destination's extension selects the format, and `OfficeReportExportOptions` carries the rows:

```csharp
using OfficeIMO;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
var result = await OfficeConverter.ConvertAsync("RegionalSales.rdlc", "Sales.pdf", new OfficeConversionOptions {
    RouteOptions = new OfficeReportExportOptions { DataPath = "sales.json" }
});
Console.WriteLine(result.HasLoss);
```

The JSON file holds one array of rows per dataset, with the report's own field names. `parameters` is optional, and a report with one dataset also accepts a plain array of rows:

```json
{
  "datasets": { "Sales": [{ "Region": "North", "Amount": 37.5 }, { "Region": "South", "Amount": 7.5 }] }
}
```

Write numbers with a decimal point and dates as `2026-01-31` or `2026-01-31T18:30:00`. A date keeps the time as written, whatever its offset. Set `Data` to pass rows from code, and `Parameters` for report parameters. For a Crystal report, `Crystal.UseSavedData` uses the rows stored in the file and `Crystal.FormatKey` decrypts it; [the Crystal README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting.Crystal/README.md#the-format-key) explains the key. No query ever runs.

To preview a report or save it several times, load it with `CrystalReport.Load` or `RdlReport.Load` and attach the same rows with `report.WithData(options.ReadData(report))`.

`OfficeReportInspection.Inspect` checks which outputs a report supports without running it:

```csharp
var inspection = OfficeReportInspection.Inspect("RegionalSales.rdlc");
Console.WriteLine(inspection.OutputCodes["Pdf"]); // REPORT_DEFINITION_SUPPORTED
```

[OfficeIMO.Reporting](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) has the typed API and says what renders today.

## Access databases

Use the `mdb-accdb` and `accdb-mdb` conversion routes for [qualified Jet 4 and ACE 12 tables](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#mdb-and-accdb-feature-assessment).
Both routes require lossless conversion and a new file. The runner reopens the staged database and scans its rows before publishing.
Use the native `AccessDocument.AssessSave` method to review rejected features or permitted omissions.

```csharp
using OfficeIMO.Access;
using OfficeIMO.Workflows;

using var source = AccessDocument.Load("customers.accdb");
var export = source.Tables["Customers"].SaveAsCsv("customers.csv", new AccessTableExportOptions { MaxRows = 10_000 });
Console.WriteLine(export.ItemsWritten);
```

Use `SaveAsExcel` for an XLSX workbook. CSV escapes formula-like text and represents null and empty text as blank fields. An existing file is replaced unless you set `FileConflict`. To extract attachments, call `source.Tables["Customers"].ExportAttachments("Files", "customer-files")` from `OfficeIMO.Access`. The directory must be new. The result maps generated names to the stored file metadata.

### Export an Access report

Prepare a report, supply its rows and save the [paginated pages](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/README.md#draw-report-pages) as PDF, HTML or images. Paper size, margins, clipping, page numbers and control positions stay the same in each format.

```csharp
using OfficeIMO;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Workflows;

using var source = AccessDocument.Load("inventory.accdb");
var plan = source.Reports["StockSummary"].PrepareReport();
var rows = new[] {
    new AccessRowValues { ["Item"] = "Paper", ["Units"] = 12 },
    new AccessRowValues { ["Item"] = "Ink", ["Units"] = 3 }
};
var paper = new AccessReportPageSettings(OfficePageSizes.A4, OfficeLength.Inches(0.25));
var pages = plan.Paginate(rows, paper).ToArray();

pages.SaveAsPdf("StockSummary.pdf");
pages.SaveAsHtml("StockSummary.html", new AccessHtmlExportOptions { Title = "Stock summary" });
pages.SaveAsImages("StockSummary", new AccessImageExportOptions { Scale = 1.5 });
```

The example expects a report with `Item` and `Units` fields. Supply filtered and ordered rows for the report. Access events, macros and saved queries stay inert. `ToArray` keeps the pages for several exports. For one large PDF or HTML file, pass the sequence from `Paginate` directly so each page is read once.

PDF text is embedded and searchable. Set `AccessPdfExportOptions.Font` to choose the font. Without it the export embeds the installed Arial, Liberation Sans or Arimo and fails when none is available. Images use the same fallback. Set `FontFamily` and register the font bytes in `Fonts` for output that does not depend on the computer. HTML uses inline SVG with a page per sheet and requests the font on the viewer's system.

Each export accepts up to 100,000 controls and four million text characters across its pages. All three exports fail instead of dropping content. Set `LossPolicy = OfficeLossPolicy.Report` to accept reductions and read them in the returned report. `MaxPages` limits PDF and HTML, and `MaxOutputs` limits images. Each export accepts up to 64 MiB of embedded PNG data per report, counting every placement. A scale of 1 produces 96 dpi images. `PageSelector` uses one-based positions and preserves repeats. Every method has an asynchronous overload, and `ToPdf`, `ToHtml` and `ToImages` return the output in memory.

## Print a document

```csharp
using OfficeIMO;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

await new PrintService().PrintAsync(PrintRequest.FromFile("proposal.docx").WithConversion());
```

This converts the document and prints it on the default printer. Choose the layout and printer settings on a request:

```csharp
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

PrintRequest request = PrintRequest.FromFile("proposal.docx", "Office printer").WithConversion();
request.Layout.PagesPerSheet = 2;
request.Delivery.Duplex = PrintDuplex.LongEdge;
PrintResult result = await new PrintService().PrintAsync(request);
```

`ToPrintRequest()` prints an open Word document, workbook or presentation with its unsaved changes. The [OfficeIMO.Printing](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Printing/README.md) package does the printing. Reference it alone to print PDF, XPS and images.

## Limits

Each job validates its output before publishing it and reports what a conversion couldn't carry. Route coverage follows the [conversion route catalog](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/conversion-routes.md), and the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md) lists the workflow operations.

## Learn more

- [Workflows docs](https://officeimo.com/docs/workflows/) on officeimo.com and the [Workflows guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md).
- [OfficeIMO Studio](https://officeimo.com/studio/), the `officeimo` CLI ([OfficeIMO.Tool](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Tool/README.md)) and [PSWriteOffice](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/README.MD) run these workflows.

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: the OfficeIMO format, conversion and PDF packages it orchestrates. It starts no browser, calls no hosted service and bundles no provenance tool.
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
| Convert | 0 | 61 | 0 | 0 | 0 | 0 |
| Export | 3 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Workflows` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
