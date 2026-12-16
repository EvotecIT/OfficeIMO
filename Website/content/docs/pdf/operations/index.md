---
title: "PDF Inspection, Extraction, and Operations"
description: "Preflight, repair, extract, merge, split, stamp, optimize, convert to PDF/A, redact, and inspect PDFs with structured reports. Includes examples and API links."
layout: docs
verified: 2026-11-14
---

`OfficeIMO.Pdf` can operate on existing PDFs as well as author new ones. The read path exposes preflight and diagnostic reports so an application can distinguish a readable file from one that required recovery or cannot be safely rewritten.

## Start with a check

```csharp
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("incoming.pdf");
PdfAnalysisReport analysis = pdf.Analyze();
if (!analysis.CanRead) {
    throw new InvalidDataException("The PDF cannot be read safely.");
}
```

`Analyze()` combines health, diagnostics, repair, optimization and signature evidence. Treat `CanRead` and `CanRewrite` separately: extraction may be possible even when a safe mutation is not. `AssessMutations()` lists which page, form, metadata and signing operations are allowed for this file.

## Extract content and assets

```csharp
using OfficeIMO.Pdf;

PdfDocumentReadResult result = PdfDocument.Load("Service-review.pdf").Read();
foreach (PdfLogicalPage page in result.Pages) {
    Console.WriteLine($"Page {page.PageNumber}: {page.Paragraphs.Count} paragraphs, {page.Tables.Count} tables");
}
Console.WriteLine(result.ExtractMarkdown());
```

`Read()` returns paragraphs, headings, lists, tables, links, form fields and attachment metadata per page. `pdf.Images.Extract()` and `pdf.Attachments.Extract()` return image and embedded-file bytes, and Reader adapters normalize PDF content with other document families for ingestion pipelines.

## Compose existing documents

```csharp
using OfficeIMO.Pdf;

PdfDocument.Load("Service-review.pdf")
    .Append("Appendix.pdf")
    .Pages.Rotate(90, 2)
    .Save("Review-pack.pdf");

IReadOnlyList<PdfDocument> parts = PdfDocument.Load("Review-pack.pdf").Pages.Split();
for (int i = 0; i < parts.Count; i++) parts[i].Save($"Review-pack-{i + 1}.pdf");
```

Page operations return a new document and do not overwrite the source; save the result to a different path to keep the original. `first.Append(others, options)` combines several loaded documents under an explicit structure policy and returns the merge report with the merged document, and `pdf.Pages.SplitForProduction(...)` splits by page count, boundary text or target size.

Stamp and watermark operations support text, images and imported pages. Annotation editors, page operations, metadata changes, and optimization produce mutation evidence where signatures or structural constraints matter.

## Convert an existing PDF to PDF/A

```csharp
using OfficeIMO.Pdf;

try {
    PdfDocument.Load("Service-review.pdf").SaveAsPdfA("Service-review-archive.pdf", new PdfAExportOptions {
        Profile = PdfComplianceProfile.PdfA3B,
        Attachments = PdfAAttachmentPolicy.Refuse
    });
} catch (PdfAConversionException refused) {
    foreach (PdfAConversionViolation violation in refused.Report.Violations) {
        Console.WriteLine($"{violation.Reason} at {violation.Location}: {violation.Message}");
    }
}
```

Conversion targets PDF/A-2b, 2u, 3b, 3u, 4 or 4f. It fixes what it can without moving anything on the page and lists every change in `Report.Changes`. When something cannot be made compliant without changing the content, nothing is produced and `PdfAConversionException.Report.Violations` lists every reason by location and object number. `ToPdfA` returns the converted document instead of writing it, and `SaveAsPdfAAsync` writes without blocking.

The same conversion is available as `OfficeWorkflow.ConvertToPdfA` in `OfficeIMO.Workflows`, as `officeimo pdf convert-to-pdfa` in the command-line tool, and as the `officeimo_convert_pdf_to_pdfa` MCP tool.

## Print a PDF

`OfficeIMO.Printing` prints to Windows queues, CUPS queues on Linux and macOS, and IPP network printers:

```csharp
using OfficeIMO.Printing;

await new PrintService().PrintAsync(PrintRequest.FromFile("report.pdf"));
```

This uses the default printer and its own paper. Prepare a request to choose the layout, preview the sheets and check the printer first:

```csharp
using OfficeIMO.Printing;

var printers = new PrintService();
PrintRequest request = PrintRequest.FromFile("report.pdf", "Office printer");
request.Layout.PagesPerSheet = 2;
request.Delivery.Duplex = PrintDuplex.LongEdge;

PreparedPrint prepared = await printers.PrepareAsync(request);
File.WriteAllBytes("sheet-1.png", prepared.Job.RenderSheet(1, dpi: 96).ToBytes());
PrintPreflight check = await prepared.PreflightAsync();
if (check.CanSubmit) {
    PrintResult result = await prepared.SubmitAsync();
    PrintJobStatus status = await printers.WaitForJobAsync(result.Submission, TimeSpan.FromMinutes(5));
    Console.WriteLine(status.State);
}
```

`PrintJob.Create` lays out the same sheets for a PDF you have open, without asking a printer. Use it to show a preview:

<!-- docs-picture: pdf-print-sheet sheet-1.png -->
```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Printing;

PdfDocument handout = PdfDocument.Create(pdf => pdf.Content(content => content
    .H1("Opening checklist")
    .Table(new[] {
        new[] { "Task", "Done" },
        new[] { "Switch on the lights", "" },
        new[] { "Start the till", "" },
        new[] { "Unlock the front door", "" } })
    .PageBreak()
    .H1("Closing checklist")
    .Table(new[] {
        new[] { "Task", "Done" },
        new[] { "Count the till", "" },
        new[] { "Set the alarm", "" },
        new[] { "Lock the front door", "" } })),
    new PdfCreateOptions { Theme = OfficeTheme.Modern, PageSetup = { Size = PdfPageSizes.A5 } });

PrintJob job = PrintJob.Create(handout, new PrintLayoutOptions { PagesPerSheet = 2 });
File.WriteAllBytes("sheet-1.png", job.RenderSheet(1, dpi: 96).ToBytes());
Console.WriteLine($"{job.Plan.SourcePageCount} pages on {job.Plan.Sheets.Count} sheet");
```

<figure class="imo-docs-result"><a href="/images/docs/pdf-print-sheet.webp" data-pf-media><img src="/images/docs/pdf-print-sheet.webp" alt="Two checklist pages side by side on one sheet of paper" width="975" height="223" loading="lazy" decoding="async" /></a><figcaption>Two pages on one A4 sheet, as the printer will receive it.</figcaption></figure>

A setting the printer doesn't support is left out and listed in `IgnoredSettings`. Set `RequireExactSettings` to refuse the job instead.

```powershell
Send-OfficePrintJob -Path .\report.pdf

$options = @{ Path = '.\report.pdf'; PrinterName = 'Office printer'; Duplex = 'LongEdge'; RequireExactSettings = $true }
$check = Test-OfficePrintJob @options
if ($check.CanSubmit) {
    Send-OfficePrintJob @options | Get-OfficePrintJob -Wait -TimeoutSeconds 120
}
```

- **Open documents:** use `ToPrintRequest()` on an open PDF and `FromStream` for PDF, XPS, PNG or JPEG data. Add `OfficeIMO.Workflows` to print Word, Excel, PowerPoint, HTML and Markdown.
- **Security:** PDF print restrictions are enforced. `RequireEncryption` refuses unencrypted printer connections, and credentials are sent only over `ipps://` unless you allow otherwise.
- **Receipt:** the result confirms that the queue accepted the job, not that paper came out. After a `PrinterException` with the reason `DeliveryUncertain`, check the queue before printing again.

The [printing guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.printing-guide.md) covers printer settings, authentication, errors and delivery. From the command line, use `officeimo workflow print report.pdf`.

## Redaction is removal, not decoration

Use `pdf.Redactions.Search(...)` to build a reviewable plan, then `Apply(plan)` to remove the content and verify the saved bytes. Call `ThrowIfUnverified()` on the result before saving or sharing it: evidence can report residual or inconclusive matches. Drawing a black rectangle over text is not redaction; the original content may remain extractable.

## Operational policy

Set input-size, page-count, decompression, attachment, and timeout limits for untrusted documents. Keep repair diagnostics, mutation reports, and verification results with the job record when reproducibility matters.
