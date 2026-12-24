---
title: "Add page numbers to a PDF"
description: "Add page numbers at the top or bottom of a PDF, choose the style and first number, see them on the page, and save a copy in your browser or from .NET."
meta.workflow_id: "page-numbers"
meta.eyebrow: "Edit a PDF"
meta.source_format: "PDF"
meta.destination_format: "Numbered PDF copy"
meta.package: "OfficeIMO.Pdf"
meta.package_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.runtime: "Browser-local WebAssembly or .NET"
meta.primary_url: "/browser/add-page-numbers/"
meta.primary_label: "Add page numbers in the browser"
meta.secondary_url: "/docs/pdf/watermarks-stamps/"
meta.secondary_label: "Read the .NET guide"
meta.summary_title: "Page number summary"
meta.limit: "The browser takes one PDF up to 25 MB and 500 pages. A digitally signed PDF is refused, because numbering would break its signature."
meta.related_url: "/pdf/"
meta.related_label: "Browse all PDF workflows"
meta.howto.name: "Number the pages of a PDF copy"
meta.howto.description: "Choose where the numbers go and how they look, check them on the page, and save a copy."
meta.howto.steps:
  - name: "Open"
    text: "Choose a PDF. Numbers appear at the bottom of each page straight away."
  - name: "Adjust"
    text: "Pick one of six positions, a style, a text size and the first number."
  - name: "Download"
    text: "Look through the pages and download the numbered copy."
---

The numbers are added as real text on top of the page. Existing numbers are not found or replaced, so check the preview if the document already has some.

You can write your own wording, such as `Strona {n} z {total}`. `{n}` is the page number and `{total}` is the last number.

**Also in Studio:** page numbers, headers and Bates numbering in [OfficeIMO Studio](/studio/#feature-page-stamps).

## Add page numbers from .NET

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument document = PdfDocument.Load("report.pdf");
document.Stamp.Content((canvas, page) => canvas.Text(
    $"Page {page.PageNumber} of {page.PageCount}",
    x: OfficeLength.Points(28), y: page.Height - OfficeLength.Points(40),
    width: page.Width - OfficeLength.Points(56), height: OfficeLength.Points(16),
    fontSize: OfficeLength.Points(10), alignment: OfficeAlignment.Center));

document.Save("report.numbered.pdf");
```

The callback runs once for each page and gets its size and number. Pages where it draws nothing stay as they are, which is how a cover stays without a number.
