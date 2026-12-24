---
title: "Fill and Flatten PDF Forms"
description: "List AcroForm fields, fill them by name, flatten the result, exchange XFDF data, and add form fields to new PDFs with OfficeIMO.Pdf and PSWriteOffice."
layout: docs
packages:
  - OfficeIMO.Pdf
cmdlets:
  - Set-OfficePdfFormField
limits: "On hybrid AcroForm/XFA forms the AcroForm fields are filled; XFA-aware viewers may keep showing the original XFA data. For signed or certified forms, `Forms.AppendRevision(values)` adds the values as a new revision after the original bytes instead of rewriting the file. For answers the form's own font can't write, set `AppearanceFontFamily` on the options of either method; `AppendRevision` also needs `GenerateAppearanceStreams = true` to draw them."
search_terms:
  - fill pdf form
  - acroform
  - flatten pdf
verified: 2026-11-14
---

PDF forms (AcroForms) are named fields: text boxes, check boxes, choice lists, and radio groups. Fill them by field name. Filling keeps the fields editable; flattening turns their values into ordinary page content so they can no longer be changed.

## List the fields in a form

### C#

```csharp
using OfficeIMO.Pdf;

PdfDocumentInfo info = PdfDocument.Load("Application.pdf").Inspect();
foreach (PdfFormField field in info.FormFields) {
    Console.WriteLine($"{field.Name} = {field.Value} ({field.Kind})");
}
```

### PowerShell

```powershell
Get-OfficePdfFormField -Path .\Application.pdf | Select-Object Name, FieldType, Value
```

## Fill a form

### C#

```csharp
using OfficeIMO.Pdf;

var values = new Dictionary<string, string> {
    ["Applicant.Name"] = "Adele Vance",
    ["Approval.Status"] = "Approved"
};

// Fill and keep the fields editable
using var application = PdfDocument.Load("Application.pdf");
application.Forms.Fill(values);
application.Save("Application-filled.pdf");

// Save another copy with the values fixed on the page
application.Forms.Flatten();
application.Save("Application-final.pdf");
```

### PowerShell

```powershell
Set-OfficePdfFormField -Path .\Forms\Access-Request.pdf -OutputPath .\Forms\Access-Request-Ada.pdf `
    -Value @{ Requester = 'Ada Lovelace'; System = 'ERP' }

Set-OfficePdfFormField -Path .\Forms\Access-Request.pdf -OutputPath .\Forms\Access-Request-Final.pdf `
    -Value @{ Requester = 'Ada Lovelace'; System = 'ERP' } -Flatten
```

## Flatten an already filled form

### C#

```csharp
using OfficeIMO.Pdf;

using var application = PdfDocument.Load("Application-filled.pdf");
application.Forms.Flatten();
application.Save("Application-flat.pdf");
```

## Exchange form data as XFDF

XFDF is the XML form-data format used by Acrobat and many document workflows. Export the values from one PDF and import them into another copy of the same form.

### C#

```csharp
using OfficeIMO.Pdf;

string xfdf = PdfDocument.Load("Application-filled.pdf").Forms.ExportXfdf();
File.WriteAllText("Application.xfdf", xfdf);

using var application = PdfDocument.Load("Application.pdf");
application.Forms.ImportXfdf(File.ReadAllText("Application.xfdf"));
application.Save("Application-restored.pdf");
```

### PowerShell

```powershell
Export-OfficePdfXfdf -Path .\Application-filled.pdf -OutputPath .\Application.xfdf
Import-OfficePdfXfdf -Path .\Application.pdf -XfdfPath .\Application.xfdf -OutputPath .\Application-restored.pdf
```

## Add form fields to a new PDF

### C#

<figure class="imo-docs-result"><a href="/images/docs/pdf-forms.webp" data-pf-media><img src="/images/docs/pdf-forms.webp" alt="A training application with two text fields, one of them filled" width="432" height="305" loading="lazy" decoding="async" /></a><figcaption>Readers can type into the fields. The names are the ones used to fill the form above.</figcaption></figure>

<!-- docs-picture: pdf-forms Application.pdf -->
```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Training application")
        .Paragraph("Applicant name")
        .TextField("Applicant.Name")
        .Paragraph("Approval status")
        .TextField("Approval.Status", value: "Waiting for approval")),
        new PdfCreateOptions { Theme = OfficeTheme.Modern })
    .Save("Application.pdf");
```

### PowerShell

```powershell
New-OfficePdf -Path .\Review.pdf {
    PdfHeading 'Review'
    PdfFormField -Name Reviewer -Type Text -Value 'Unassigned' -Width 320 -Height 24
    PdfFormField -Name Decision -Type Choice -Option Approve,Reject,Defer -Value Defer
}
```
