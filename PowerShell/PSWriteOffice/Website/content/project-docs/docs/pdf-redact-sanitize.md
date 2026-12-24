---
title: "Redact, Sanitize, and Optimize PDF Files"
description: "Remove sensitive content by detected coordinates, sanitize interactive structures, and optimize a verified delivery copy."
layout: docs
---

Redaction, sanitization, and optimization are separate operations. Redaction removes selected content. Sanitization removes or normalizes risky document structures according to policy. Optimization changes representation to reduce or simplify the file.

## Redact detected text

Use `Get-OfficePdfRedactionPlan -Text` when you want to preview the matching areas, or pass the same literal text directly to `Remove-OfficePdfContent`:

```powershell
Get-OfficePdfRedactionPlan -Path '.\Incident.pdf' -Text 'Secret account'

Remove-OfficePdfContent `
    -Path '.\Incident.pdf' `
    -OutputPath '.\Incident-Redacted.pdf' `
    -Text 'Secret account'
```

The [redact-detected-text recipe](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/Examples/Pdf/Recipe-Pdf-RedactDetectedText.ps1) shows the same operation with a self-contained source PDF.

## Prepare a delivery copy

`Optimize-OfficePdf -Sanitize -PassThru` writes a sanitized file and returns its report. `Optimize-OfficePdf -PassThru` reports optimization actions and the size outcome. Neither should overwrite the only source copy in an auditable workflow.

Optimization is lossless unless `-ImageQuality` or `-TargetSize` allows photos and scans to lose detail: `Optimize-OfficePdf -Path .\Scan.pdf -OutputPath .\Scan-Small.pdf -TargetSize 1MB` keeps the best quality that fits and warns when none does. `1MB` is 1,048,576 bytes in PowerShell; use `1000000` for a limit in decimal megabytes.

The [sanitize-and-optimize recipe](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/Examples/Pdf/Recipe-Pdf-SanitizeAndOptimize.ps1) keeps the source, sanitized copy, and optimized delivery file separate.

To remove author names, comments and other metadata from PDF and Office files in one pass, see [Clean files before sharing](/docs/pswriteoffice/before-sharing/).

Visual black boxes are not automatically secure redactions. Use the redaction command and verify extracted content rather than relying on a stamp or shape to hide text.
