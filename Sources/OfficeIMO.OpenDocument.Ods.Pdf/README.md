# OfficeIMO.OpenDocument.Ods.Pdf

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.OpenDocument.Ods.Pdf)](https://www.nuget.org/packages/OfficeIMO.OpenDocument.Ods.Pdf)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.OpenDocument.Ods.Pdf?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.OpenDocument.Ods.Pdf)

Bidirectional ODS and PDF conversion without Word or PowerPoint dependencies. ODS to PDF converts the spreadsheet through [OfficeIMO.Excel.OpenDocument](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel.OpenDocument/README.md) and prints it with the [Excel PDF engine](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel.Pdf/README.md). PDF to ODS reconstructs detected tables through the PDF-to-Excel and Excel-to-ODS adapters.

## Install

```powershell
dotnet add package OfficeIMO.OpenDocument.Ods.Pdf
```

## Quick start

```csharp
using OfficeIMO;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.Pdf;

OdsDocument workbook = OdsDocument.Load("budget.ods");
OfficeConversionReport report = workbook.SaveAsPdf("budget.pdf", new OdsPdfExportOptions {
    ExcelPdfOptions = new ExcelPdfExportOptions { PageSize = OfficePageSizes.A4 }
});
foreach (OfficeDiagnostic finding in report.Diagnostics)
    Console.WriteLine($"{finding.Location}: {finding.LossKind} {finding.Message}");

// Reject the conversion when either stage approximates, skips or cannot map content.
workbook.SaveAsPdf("budget-strict.pdf", new OdsPdfExportOptions {
    LossPolicy = OfficeLossPolicy.Fail
});

PdfDocument pdf = PdfDocument.Load("statement.pdf");
OfficeConversionReport odsReport = pdf.SaveAsOds("statement.ods");
```

Forward conversion takes `OdsPdfExportOptions` (`OdsExcelOptions` for the OpenDocument import, `ExcelPdfOptions` for the PDF engine, `LossPolicy`); `SaveAsPdf`, `SaveAsPdfAsync` and `ToPdfAsync` return the report of both stages, and `ToPdf` passes it to `OnReport`. With `LossPolicy = OfficeLossPolicy.Fail`, a loss in the spreadsheet stage throws `OdfConversionLossException` and one in the PDF stage throws `OfficeConversionException`. Reverse conversion takes `PdfOdsExportOptions` (`PdfExcelOptions`, `ExcelOdsOptions`, `LossPolicy`) on a `PdfDocument` or `PdfDocumentReadResult`: `ToOds(options)`, `ToOdsAsync`, `SaveAsOds` and `SaveAsOdsAsync`. The report from `ToOds` and `ToOdsAsync` is a `PdfOdsConversionReport`; cast it to read the separate PDF and OpenDocument stage reports. `SaveAsOds` and `SaveAsOdsAsync` return a plain `OfficeConversionReport` with the diagnostics of both stages.

## What it exports

- Each visible sheet with content prints through the Excel PDF engine, with searchable cell text, cell styles, merges, column widths and row heights.
- Each sheet uses its own page style: paper, orientation, margins, scaling, headers, footers and manual page breaks. Pages without content and sheets marked as not printed are left out.
- Sheet print ranges (`OdsSheet.PrintRanges`) on the same sheet become the print area.
- Charts, pivot tables, validations and conditional formatting follow the [ODS-to-Excel mapping](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel.OpenDocument/README.md); content outside that mapping is reported, not dropped silently.
- The blank styled run that LibreOffice and Excel write to pad each row to the sheet edge does not become printed pages.

PDF imports accept `PdfExcelExportOptions.PreserveColumnProportions` through `PdfOdsExportOptions.PdfExcelOptions`. This optional policy retains detected relative column widths, with the [shared import settings and fallback behavior](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf.Excel/README.md#import-structured-pdf-data). ODS widths use the spreadsheet adapter's approximate unit conversion; physical PDF dimensions and exact printer geometry are not guaranteed. `PdfOdsConversionReport.PdfReport.Entries` exposes whether each table applied the proportions.

## Current limits

- The spreadsheet stage inherits the ODS-to-XLSX limits: borders, value-dependent alignment, blank cells styled only by row, column or family defaults, and unsupported validation, chart and pivot shapes are reported as loss.
- Automatic page breaks follow the stored row heights. LibreOffice measures rows again with its own fonts, so long sheets can break elsewhere.
- PDF to ODS reconstructs table-shaped content only and reports other page content as loss; free text, charts, formulas and scans without OCR are not rebuilt.

## Related packages

- [OfficeIMO.OpenDocument](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.OpenDocument/README.md) reads, edits and writes ODS.
- [OfficeIMO.Excel.OpenDocument](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel.OpenDocument/README.md) converts between ODS and XLSX.
- [OfficeIMO.OpenDocument.Odt.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.OpenDocument.Odt.Pdf/README.md) and [OfficeIMO.OpenDocument.Odp.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.OpenDocument.Odp.Pdf/README.md) cover ODT and ODP.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 1 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.OpenDocument.Ods.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
