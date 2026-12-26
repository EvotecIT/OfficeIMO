# OfficeIMO.OpenDocument.Odt.Pdf

Bidirectional ODT and PDF conversion, and ODT page images, without Excel or PowerPoint dependencies.

## Install

```sh
dotnet add package OfficeIMO.OpenDocument.Odt.Pdf
```

```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;

OdtDocument source = OdtDocument.Load("proposal.odt");
OfficeConversionReport pdfReport = source.SaveAsPdf("proposal.pdf", new OdtPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail });

PdfDocument pdf = PdfDocument.Load("proposal.pdf");
OfficeConversionReport odtReport = pdf.SaveAsOdt("reconstructed.odt");
```

Forward conversion takes `OdtPdfExportOptions` (`OdtWordOptions` for the OpenDocument import, `WordPdfOptions` for the PDF engine, `LossPolicy`); `SaveAsPdf`, `SaveAsPdfAsync` and `ToPdfAsync` return the report of both stages, and `ToPdf` passes it to `OnReport`. Reverse conversion takes `PdfOdtExportOptions` (`PdfWordOptions`, `WordOdtOptions`, `LossPolicy`) on a `PdfDocument` or `PdfDocumentReadResult`. The save methods take a path or a stream: `ToOdt(options)`, `ToOdtAsync`, `SaveAsOdt` and `SaveAsOdtAsync`. The report from `ToOdt` and `ToOdtAsync` is a `PdfOdtConversionReport`; cast it to read the separate PDF and OpenDocument stage reports. `SaveAsOdt` and `SaveAsOdtAsync` return a plain `OfficeConversionReport` with the diagnostics of both stages. PDF to ODT is semantic reconstruction through the PDF-to-Word and Word-to-ODT adapters. Inspect both stage reports when fidelity matters.

## Page images

ODT pages render through the Word page renderer, and the image results keep the ODT conversion diagnostics. `ToImages`/`ToImagesAsync` return rich encoded results; `SaveAsImages`/`SaveAsImagesAsync` save them with shared limits, cancellation and file-conflict policy.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.OpenDocument.Odt.Pdf;

using var source = OdtDocument.Load("input.odt");
var options = new OdtImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = 1.5 };
IReadOnlyList<OfficeImageExportResult> images = source.ToImages(options);
OfficeConversionReport saved = await source.SaveAsImagesAsync("pages", options);
```

See the [shared image options, selection and diagnostics](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.image-export.md).

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 2 | 0 | 0 | 0 | 0 |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.OpenDocument.Odt.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
