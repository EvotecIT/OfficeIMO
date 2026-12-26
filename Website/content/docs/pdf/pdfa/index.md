---
title: "Convert to PDF/A"
description: "Convert existing PDFs to PDF/A-1, PDF/A-2, PDF/A-3 or PDF/A-4, check readiness, and create archival PDF/A documents with OfficeIMO.Pdf and the CLI."
layout: docs
packages:
  - OfficeIMO.Pdf
cmdlets:
  - Test-OfficeDocument
limits: "OfficeIMO reports what it changed and what blocks conversion; it does not certify conformance on its own. Confirm the saved file with an independent PDF/A validator when compliance is a requirement. PDF/A-1a, PDF/A-2a, PDF/A-3a and PDF/A-4e are not conversion targets."
search_terms:
  - pdf/a
  - archive pdf
  - pdfa conversion
commands:
  - officeimo pdf convert-to-pdfa
verified: 2026-11-14
---

PDF/A is the ISO profile for long-term archiving: fonts are embedded, colors are device-independent, and features that depend on external resources are removed. OfficeIMO.Pdf supports the `PdfA2B` (default), `PdfA2U`, `PdfA3B`, `PdfA3U`, `PdfA4`, and `PdfA4F` profiles, and `PdfA1B` for archives that still ask for PDF/A-1. PDF/A-1 has no transparency, so conversion refuses files that need it; use PDF/A-2 or later for those.

## Convert an existing PDF

### C#

```csharp
using OfficeIMO.Pdf;

try {
    PdfDocument.Load("contract.pdf")
        .SaveAsPdfA("contract-archive.pdf", new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3U });
} catch (PdfAConversionException refused) {
    foreach (var violation in refused.Report.Violations) Console.WriteLine(violation);
}
```

### CLI

```sh
officeimo pdf convert-to-pdfa contract.pdf --output contract-archive.pdf --profile 3u
```

## Assess a file before converting

### C#

```csharp
using OfficeIMO.Pdf;

PdfComplianceReadinessReport readiness = PdfDocument.Load("contract.pdf")
    .AssessCompliance(PdfComplianceProfile.PdfA3U);
Console.WriteLine(readiness);
```

### PowerShell

```powershell
Test-OfficeDocument -Path .\contract.pdf -Check Compliance -Options @{ Profile = 'PdfA3U' }
```

## Create a new PDF as PDF/A

### C#

```csharp
using OfficeIMO.Pdf;

PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Archive record")
        .Paragraph("Retained for ten years.")),
        new PdfCreateOptions().PdfA(PdfComplianceProfile.PdfA2B))
    .Save("archive-record.pdf");
```

### PowerShell

```powershell
New-OfficePdf -Path .\archive-record.pdf {
    Set-OfficePdfCompliance -Profile PdfA3B -Groundwork -Language 'en-US'
    PdfHeading 'Archive record'
}
```
