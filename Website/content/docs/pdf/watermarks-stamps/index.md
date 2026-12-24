---
title: "Watermarks, Stamps, and Metadata"
description: "Add text or image watermarks and stamps to new or existing PDFs and set title, author, and keywords with OfficeIMO.Pdf and PSWriteOffice."
layout: docs
packages:
  - OfficeIMO.Pdf
cmdlets:
  - Add-OfficePdfStamp
search_terms:
  - watermark pdf
  - stamp pdf
  - pdf metadata
verified: 2026-11-14
---

A watermark is drawn across the page, usually behind or over the content with low opacity. A stamp places text or an image at a position on selected pages, such as an approval mark or a page label. Positions are measured in points from the bottom-left corner of the page.

## Watermark a new PDF

### C#

<figure class="imo-docs-result"><a href="/images/docs/pdf-watermark.webp" data-pf-media><img src="/images/docs/pdf-watermark.webp" alt="A service review page with a light DRAFT watermark behind the text" width="601" height="632" loading="lazy" decoding="async" /></a><figcaption>The watermark repeats on every page.</figcaption></figure>

<!-- docs-picture: pdf-watermark draft.pdf -->
```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Service review")
        .Paragraph("All scheduled checks passed in October. Two follow-ups remain open and have an owner.")
        .H2("Follow-ups")
        .List(new[] { "Rotate the certificates before 4 November.", "Renew the backup licence before 12 November." })),
        new PdfCreateOptions {
            Theme = OfficeTheme.Modern,
            PageSetup = { Size = OfficePageSizes.A5 },
            Watermark = new PdfWatermarkOptions { Text = "DRAFT", Opacity = 0.18 }
        })
    .Save("draft.pdf");
```

### PowerShell

```powershell
New-OfficePdf -Path .\draft.pdf {
    Add-OfficePdfWatermark -Text 'DRAFT' -Size 72 -Opacity 0.12 -Rotation -35 -Color '#64748B'
    PdfHeading 'Draft service review'
}
```

## Stamp an existing PDF

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using var approved = PdfDocument.Load("report.pdf");
approved.Stamp.Text("Approved", new PdfTextStampOptions {
        TargetPages = OfficePageSelector.From(1),
        X = OfficeLength.Points(450),
        Y = OfficeLength.Points(36),
        FontSize = OfficeLength.Points(12),
        Color = OfficeColor.FromRgb(22, 101, 52)
    });
approved.Save("report-approved.pdf");

using var confidential = PdfDocument.Load("report.pdf");
confidential.Stamp.Watermark(new PdfWatermarkOptions {
        Text = "Confidential",
        FontSize = OfficeLength.Points(48),
        BehindContent = true
    });
confidential.Save("report-confidential.pdf");
```

`Stamp.Image` places images, `Stamp.Watermark` takes text or `ImageBytes` with the same options used for new pages, and `Stamp.OverlayPage` puts a page from another PDF (such as letterhead) over every page.

The standard PDF fonts cover Western European text. For other text on an existing PDF, set `PdfWatermarkOptions.RenderingOptions` to `PdfCreateOptions` that carry an embedded font family.

### PowerShell

```powershell
Add-OfficePdfStamp -Path .\report.pdf -OutputPath .\report-approved.pdf -Text 'Approved' -Page 1 -X 450 -Y 36
Add-OfficePdfStamp -Path .\report.pdf -OutputPath .\report-letterhead.pdf -OverlayPath .\letterhead.pdf -Behind
```

## Set document metadata

### C#

```csharp
using OfficeIMO.Pdf;

using var report = PdfDocument.Load("report.pdf");
report.UpdateProperties(new PdfDocumentProperties { Title = "Service review", Author = "Operations" });
report.Save("report-tagged.pdf");

Console.WriteLine(PdfDocument.Load("report-tagged.pdf").Inspect().Properties.Title);
```

### PowerShell

```powershell
Set-OfficePdfDocumentProperty -Path .\report.pdf -OutputPath .\report-tagged.pdf -Title 'Service review' -Author 'Operations'
```
