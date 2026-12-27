---
title: "OfficeIMO.Pdf"
description: "Create, inspect, edit, merge, split, stamp, sign, validate, and render PDF files with a first-party .NET engine. Compare packages, examples, and limits."
layout: product
meta.showcase_id: "executive-pdf-dashboard"
meta.seo_title: "OfficeIMO.Pdf for .NET applications"
product_label: "PDF engine"
product_color: "#ef4444"
install: "dotnet add package OfficeIMO.Pdf"
nuget: "OfficeIMO.Pdf"
docs_url: "/docs/pdf/"
api_url: "/api/pdf/"
meta.software.name: "OfficeIMO.Pdf"
meta.software.application_category: "DeveloperApplication"
meta.software.operating_system: "Windows, Linux, macOS"
meta.software.download_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.software.price: 0
meta.software.price_currency: "USD"
---

## One PDF model from creation to validation

Use `OfficeIMO.Pdf` when a workflow must own the PDF rather than hand it to a desktop application. The package covers authoring, inspection, page operations, forms, attachments, annotations, rendering, signatures, and validation through the same first-party model.

```csharp
using OfficeIMO.Pdf;

using var document = PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Quarterly report")
        .Paragraph(paragraph => paragraph.AddText("Generated without Office or a browser runtime."))));
document.UpdateProperties(new PdfDocumentProperties { Title = "Quarterly report", Author = "OfficeIMO" });
document.Save("report.pdf");
```

## Start from a finished document

The [PDF samples](/showcase/pdf/) are complete C# programs for an invoice, a Factur-X invoice, a sales report with charts, a contract with signature fields, a fillable form, a shipping label and more. See every page, copy the code and open the PDF it writes.

## Choose the workflow you need

| Workflow | Use it for |
|---|---|
| Build | Reports, invoices, forms, labels, portfolios, and page-aware components |
| Inspect | Text, pages, links, images, attachments, outlines, forms, revisions, and active-content diagnostics |
| Transform | Merge, split, extract, reorder, rotate, stamp, watermark, overlay, and metadata changes |
| Archive | Convert existing PDFs to PDF/A-2, 3 or 4, with every change listed, or every reason a file can't be converted |
| Secure | CMS-backed signatures, timestamps, certificate validation, and revision-aware inspection through `OfficeIMO.Security` |
| Render | Page images and format adapters used by Word, Excel, PowerPoint, HTML, RTF, and OpenDocument packages |
| Print | Installed Windows, macOS, and Linux printers with page ranges, 1, 2, 4, 6, or 9 pages per sheet, scaling, duplex, and paper source, through `OfficeIMO.Workflows` or `officeimo workflow print`. The .NET workflow can also preview the exact rendered sheets before sending them |

Complex source formats do not map perfectly to PDF in every case. Conversion results expose diagnostics so applications can decide whether an approximation is acceptable.

## Try real PDF workflows in the browser

The [browser document workspace](/browser/inspect-pdf/) runs a focused set of `OfficeIMO.Pdf` operations through WebAssembly. Files stay in the current tab, and every successful operation produces a downloadable artifact plus a JSON report with input and output fingerprints.

| Browser task | Result |
|---|---|
| [Inspect](/pdf/inspect/) | Page, encryption, form, annotation, attachment, active-content, signature-marker, and rewrite-readiness evidence |
| Organize | [Merge PDFs](/pdf/merge/), [split PDFs](/pdf/split/), [extract PDF pages](/pdf/extract-pages/), [delete PDF pages](/pdf/delete-pages/), [reorder PDF pages](/pdf/reorder-pages/), and [rotate PDF pages](/pdf/rotate-pages/) without changing the selected source files |
| Create | [Images to PDF](/pdf/images-to-pdf/), one picture per page |
| Edit | [Page numbers](/pdf/add-page-numbers/), [watermarks](/pdf/add-watermark/), a [handwritten signature](/pdf/sign-pdf/) and [form filling](/pdf/fill-form/), saved in a new copy |
| [Optimize](/pdf/optimize/) | Deterministic lossless optimization and Fast Web View profiles without rasterizing pages |
| Protect or unlock | [AES-256 Standard password protection](/pdf/protect/), or a [separate unprotected copy](/pdf/unlock/) |
| [Redact](/pdf/redact/) | Literal text removal followed by checks of extracted text, encoded strings, and decoded streams |
| [Compare](/pdf/compare/) | A self-contained visual gallery with expected, actual, and highlighted page differences |

[Browse every PDF workflow](/pdf/), [open PDF tools](/browser/inspect-pdf/), or download the [showcase PDF](/downloads/showcase/pdf/showcase-dashboard.pdf) used by the built-in samples.

## Convert PDF content into editable formats

The workspace also exposes [PDF to DOCX](/convert/pdf-to-word/), [detected PDF tables to XLSX](/convert/pdf-tables-to-excel/), [PDF to PPTX](/convert/pdf-to-powerpoint/), and [PDF to HTML](/convert/pdf-to-html/). These are logical imports, not a promise that every fixed-position page can become the original editable source. Word reconstructs semantic content, Excel imports detected tables, and HTML supports semantic and positioned-review profiles; the browser selects positioned review so page geometry remains inspectable. PowerPoint defaults to native text boxes, detected tables, safe basic shapes, and separate supported images, with explicit visual-page, hybrid, and tables-only alternatives. Each download includes diagnostics that identify reconstructed, substituted, visual-only, truncated, or omitted content.

For application code, use the focused adapter that owns the target:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;

PdfDocument pdf = PdfDocument.Load(File.ReadAllBytes("report.pdf"));
OfficeConversionReport result = pdf.SaveAsWord("report.docx");

foreach (OfficeDiagnostic diagnostic in result.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

## Important boundaries

- Browser files are limited to 25 MiB each, ten PDFs and 75 MiB combined for multi-file tools, 500 parsed pages, 100 split outputs, and 25 pages per visual comparison. Generated artifacts are capped at 96 MiB, with a 64 MiB serialized-PDF ceiling for split archives.
- Optimization is deliberately lossless. Scan-oriented image downsampling and other lossy compression need a separate policy and evidence contract.
- OCR and searchable-PDF generation use `OfficeIMO.Pdf.Ocr` with an explicitly configured OCR provider. They are separate .NET workflows and are not included in these browser PDF tools. See the [PDF OCR API](/api/pdf-ocr/).
- Password protection is not a digital signature. CMS-backed signing, timestamping, trust validation, and revision inspection remain .NET workflows through `OfficeIMO.Pdf` and `OfficeIMO.Security`.
- Filling a visual signature field is also different from applying a cryptographic signature. Applications should present those actions separately.
- Printing is a .NET and command-line workflow. The browser tools leave printing to the browser. A returned job identifier confirms that the queue accepted the job, not that paper came out.
