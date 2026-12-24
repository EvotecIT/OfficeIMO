---
title: "Turn images into a PDF"
description: "Put photos, receipts and scans into one PDF, one picture per page, with a chosen order, paper size and margin, in your browser or from .NET."
meta.workflow_id: "images-to-pdf"
meta.eyebrow: "Create a PDF"
meta.source_format: "JPEG, PNG, WebP, GIF, BMP or TIFF"
meta.destination_format: "PDF, one picture per page"
meta.package: "OfficeIMO.Pdf"
meta.package_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.runtime: "Browser-local WebAssembly or .NET"
meta.primary_url: "/browser/images-to-pdf/"
meta.primary_label: "Create a PDF from images"
meta.secondary_url: "/docs/pdf/conversion/"
meta.secondary_label: "Read the .NET guide"
meta.summary_title: "Image import summary"
meta.limit: "The browser takes up to 30 pictures, 25 MB each and 75 MB together. Text in a picture stays a picture."
meta.related_url: "/pdf/"
meta.related_label: "Browse all PDF workflows"
meta.howto.name: "Put pictures into one PDF"
meta.howto.description: "Add the pictures, set their order and page size, and write a new PDF."
meta.howto.steps:
  - name: "Add"
    text: "Choose the pictures and move them into the right order."
  - name: "Choose"
    text: "Pick A4, Letter or a page the size of each picture, and a margin."
  - name: "Download"
    text: "Create the PDF, look through its pages and download it."
---

Every picture gets its own page. Wide pictures get a sideways page, and photos that a phone stored on their side are turned the right way up.

**Also in Studio:** combine images with PDFs and Office files in [OfficeIMO Studio](/studio/#feature-combine), with no limit on the number of files.

## Create the PDF from .NET

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

string[] pictures = { "receipt-1.jpg", "receipt-2.png" };
var options = new ImagePdfExportOptions {
    FixedPageSize = OfficePageSizes.A4,
    Margin = OfficeLength.Points(18)
};

pictures.SaveAsPdf("receipts.pdf", options);
```

Leave `FixedPageSize` unset to make each page the size of its picture.

## Text in pictures

A photo of a page looks like text but isn't. You can't search or copy it. [OfficeIMO Studio](/studio/#feature-make-searchable) can recognize the words and make the PDF searchable.
