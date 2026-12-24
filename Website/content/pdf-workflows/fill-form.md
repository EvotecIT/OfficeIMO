---
title: "Fill in a PDF form"
description: "Fill in text fields, check boxes, radio buttons and lists of a PDF form on the page, then save an editable or locked copy in your browser or from .NET."
meta.workflow_id: "fill-form"
meta.eyebrow: "Edit a PDF"
meta.source_format: "PDF form"
meta.destination_format: "Filled-in PDF copy"
meta.package: "OfficeIMO.Pdf"
meta.package_url: "https://www.nuget.org/packages/OfficeIMO.Pdf"
meta.runtime: "Browser-local WebAssembly or .NET"
meta.primary_url: "/browser/fill-pdf-form/"
meta.primary_label: "Fill in a form in the browser"
meta.secondary_url: "/docs/pdf/forms/"
meta.secondary_label: "Read the .NET guide"
meta.summary_title: "Form filling summary"
meta.limit: "The browser fills in standard PDF form fields. It does not run form calculations or scripts, and cannot fill in lines that are only drawn on the page."
meta.related_url: "/pdf/"
meta.related_label: "Browse all PDF workflows"
meta.howto.name: "Fill in a copy of a PDF form"
meta.howto.description: "Type into the fields on the page, choose whether to lock the answers, and save a copy."
meta.howto.steps:
  - name: "Open"
    text: "Choose a PDF form. Its fields appear on the page, ready to type in."
  - name: "Fill in"
    text: "Type, tick and choose your answers. Press Tab to go to the next field."
  - name: "Download"
    text: "Check the pages and download the filled-in copy."
---

The copy stays a form that you or someone else can still change. Choose **Lock the answers** to turn the fields into ordinary page content.

If a form has no fields, the page says so. Some forms only have lines printed on them, and some use an older Adobe format (XFA) without standard fields.

A digitally signed form keeps its signature: your answers are added after it, if the signature allows that.

**Also in Studio:** fill in forms, import and export answers, and create fields in [OfficeIMO Studio](/studio/#feature-fill-forms).

## Fill in a form from .NET

```csharp
using System.Collections.Generic;
using OfficeIMO.Pdf;

using PdfDocument document = PdfDocument.Load("inspection.pdf");
document.Forms.Fill(new Dictionary<string, string> {
    ["inspector"] = "Anna Nowak",
    ["inspection-date"] = "2026-12-24"
}, new PdfFormFillerOptions { Flatten = false });

document.Save("inspection.filled.pdf");
```

`document.Forms.GetForInteraction().Fields` lists the field names, types and allowed values.
