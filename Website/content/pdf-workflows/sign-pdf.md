---
title: "Sign a PDF with a handwritten signature"
description: "Draw, type or upload a signature, place it on the page and save a signed PDF copy in your browser. Learn how it differs from a certificate signature."
meta.workflow_id: "sign"
meta.eyebrow: "Edit a PDF"
meta.source_format: "PDF and a signature"
meta.destination_format: "Signed PDF copy"
meta.package: "OfficeIMO.Pdf"
meta.package_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.runtime: "Browser-local WebAssembly or .NET"
meta.primary_url: "/browser/sign-pdf/"
meta.primary_label: "Sign a PDF in the browser"
meta.secondary_url: "/docs/pdf/encrypt-sign/"
meta.secondary_label: "Read the .NET guide"
meta.summary_title: "Signing summary"
meta.limit: "The browser places a picture of your signature. It does not create a certificate signature and refuses PDFs that already have one."
meta.related_url: "/pdf/"
meta.related_label: "Browse all PDF workflows"
meta.howto.name: "Put a signature on a PDF copy"
meta.howto.description: "Make a signature, move it into place on the page, and save a copy."
meta.howto.steps:
  - name: "Make"
    text: "Draw your signature, type your name or choose a picture of your signature."
  - name: "Place"
    text: "Drag it to the right spot, pull the corner to resize it, and add it to other pages if needed."
  - name: "Download"
    text: "Check the page and download the signed copy."
---

The signature is a picture on the page, like signing a printout and scanning it. Your signature and the PDF stay in the browser tab.

## Is this the right kind of signature?

| | Handwritten signature | Certificate signature |
|---|---|---|
| What it is | A picture on the page | Cryptographic data tied to a certificate |
| Shows who signed | Only by how it looks | Yes, when the certificate is trusted |
| Shows later changes | No | Yes |
| Made here | Yes | No |

Whether a picture of a signature is enough depends on the document and the country. Ask the person who needs it.

**Also in Studio:** [OfficeIMO Studio](/studio/#feature-handwritten-signature) places handwritten signatures and initials, and on some systems signs with a [certificate](/studio/#feature-certificate-signature).

## Place a signature picture from .NET

```csharp
using System.IO;
using OfficeIMO;
using OfficeIMO.Pdf;

byte[] signature = File.ReadAllBytes("signature.png");
using PdfDocument document = PdfDocument.Load("contract.pdf");
document.Stamp.Content((canvas, page) => canvas.Image(signature,
        x: page.Width * 0.6, y: page.Height * 0.8,
        width: OfficeLength.Points(160), height: OfficeLength.Points(48), altText: "Signature"),
    new PdfCanvasStampOptions { TargetPages = OfficePageSelector.Parse("last") });

document.Save("contract.signed.pdf");
```

The [signing guide](/docs/pdf/encrypt-sign/) covers certificate signatures.
