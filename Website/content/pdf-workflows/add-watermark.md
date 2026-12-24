---
title: "Add a watermark to a PDF"
description: "Put a word such as DRAFT or a logo across the pages of a PDF, set its size and strength, and save a copy in your browser or from .NET."
meta.workflow_id: "watermark"
meta.eyebrow: "Edit a PDF"
meta.source_format: "PDF, with words or a picture"
meta.destination_format: "Watermarked PDF copy"
meta.package: "OfficeIMO.Pdf"
meta.package_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.runtime: "Browser-local WebAssembly or .NET"
meta.primary_url: "/browser/add-watermark/"
meta.primary_label: "Add a watermark in the browser"
meta.secondary_url: "/docs/pdf/watermarks-stamps/"
meta.secondary_label: "Read the .NET guide"
meta.summary_title: "Watermark summary"
meta.limit: "The browser takes one PDF up to 25 MB and 500 pages. A digitally signed PDF is refused, because a watermark would break its signature."
meta.related_url: "/pdf/"
meta.related_label: "Browse all PDF workflows"
meta.howto.name: "Put a watermark on a PDF copy"
meta.howto.description: "Choose words or a picture, set how it looks, check it on the page, and save a copy."
meta.howto.steps:
  - name: "Open"
    text: "Choose a PDF. A sample watermark appears on its pages."
  - name: "Adjust"
    text: "Type your words or choose a picture, then set size, strength and direction."
  - name: "Download"
    text: "Look through the pages and download the watermarked copy."
---

A watermark tells readers what a copy is for. It doesn't stop anyone from copying the document, and someone with a PDF editor can remove it. To control who opens the file, [protect it with a password](/pdf/protect/).

A watermark behind the text keeps the text clear, but a scan or a colored background can hide it. Put it over the page in that case.

**Also in Studio:** add, change and remove watermarks in [OfficeIMO Studio](/studio/#feature-page-stamps).

## Add a watermark from .NET

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument document = PdfDocument.Load("offer.pdf");
document.Stamp.Watermark(new PdfWatermarkOptions {
    Text = "DRAFT",
    Opacity = 0.25,
    TargetPages = OfficePageSelector.Parse("1-3,last")
});

document.Save("offer.watermarked.pdf");
```

Set `ImageBytes` for a picture instead of words. For words the standard PDF fonts can't write, register an embedded font on `RenderingOptions`.
