---
title: "Convert OpenDocument to and from Office"
description: "Convert ODT to DOCX, ODS to XLSX and ODP to PPTX and back, and read the per-feature report of what was mapped, approximated or lost."
order: 40
verified: 2026-11-14
commands:
  - officeimo convert
packages:
  - OfficeIMO.Word.OpenDocument
  - OfficeIMO.Excel.OpenDocument
  - OfficeIMO.PowerPoint.OpenDocument
cmdlets:
  - Convert-OfficeDocument
  - New-OfficeWordOdtOptions
  - New-OfficeOdtWordOptions
  - New-OfficeExcelOdsOptions
  - New-OfficeOdsExcelOptions
  - New-OfficePowerPointOdpOptions
  - New-OfficeOdpPowerPointOptions
related:
  - /docs/open-document/
  - /docs/open-document/create-read/
  - /docs/open-document/convert-pdf/
  - /docs/cli/convert/
limits: Conversion maps a documented feature subset; tracked changes, charts, SmartArt, content controls and section-specific layout are reported as loss rather than carried over.
search_terms:
  - odt to docx
  - docx to odt
  - ods to xlsx
  - xlsx to ods
  - odp to pptx
  - pptx to odp
---

Each Office format has its own adapter package, so a Word-only application does not carry the Excel or PowerPoint engines. Conversion is explicit and returns an `OdfConversionReport` that lists every feature as converted, approximated, skipped or unsupported, so a pipeline can reject unexpected changes instead of trusting a successful save.

| From | To | Package | Methods |
|---|---|---|---|
| `WordDocument` | ODT | `OfficeIMO.Word.OpenDocument` | `ToOdt`, `SaveAsOdt` with `WordOdtExportOptions` |
| `OdtDocument` | DOCX | `OfficeIMO.Word.OpenDocument` | `ToWord`, `SaveAsWord` with `OdtWordExportOptions` |
| `ExcelDocument` | ODS | `OfficeIMO.Excel.OpenDocument` | `ToOds`, `SaveAsOds` with `ExcelOdsExportOptions` |
| `OdsDocument` | XLSX | `OfficeIMO.Excel.OpenDocument` | `ToExcel`, `SaveAsExcel` with `OdsExcelExportOptions` |
| `PowerPointDocument` | ODP | `OfficeIMO.PowerPoint.OpenDocument` | `ToOdp`, `SaveAsOdp` with `PowerPointOdpExportOptions` |
| `OdpDocument` | PPTX | `OfficeIMO.PowerPoint.OpenDocument` | `ToPowerPoint`, `SaveAsPowerPoint` with `OdpPowerPointExportOptions` |

Every method has an `Async` form and a stream overload.

## Convert Word to ODT and back

### C#

```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

using (WordDocument word = WordDocument.Load("report.docx")) {
    OfficeConversionReport report = null!;
    using OdtDocument odt = word.ToOdt(new() { OnReport = r => report = r });
    odt.Save("report.odt");

    foreach (OdfConversionMapping mapping in ((OdfConversionReport)report).Mappings) {
        if (mapping.Status != OdfConversionMappingStatus.Converted) {
            Console.WriteLine($"{mapping.Feature}: {mapping.Status} ({mapping.Count}) {mapping.Message}");
        }
    }
}

using (OdtDocument source = OdtDocument.Load("proposal.odt")) {
    OfficeConversionReport saved = source.SaveAsWord("proposal.docx");
    Console.WriteLine(saved.HasLoss ? "Converted with loss" : "Converted");
}
```

The Word adapter maps headings, paragraphs and their formatting, lists, tables and merges, inline images, hyperlinks, bookmarks, page layout, default and first-page headers and footers, footnotes and endnotes, and page number, page count, date and time fields.

### PowerShell

```powershell
Convert-OfficeDocument -Path ./report.docx -OutputPath ./report.odt
Convert-OfficeDocument -Path ./proposal.odt -OutputPath ./proposal.docx -FailOnLoss

$options = New-OfficeWordOdtOptions -NoImages -NoHeadersAndFooters
Convert-OfficeDocument -Path ./report.docx -To OpenDocument -OutputPath ./report.odt -Options $options
```

### CLI

```sh
officeimo convert report.docx report.odt
officeimo convert proposal.odt proposal.docx --require-no-loss
```

## Convert Excel to ODS and back

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;

using (ExcelDocument workbook = ExcelDocument.Load("report.xlsx")) {
    OfficeConversionReport report = workbook.SaveAsOds("report.ods", new ExcelOdsExportOptions {
        LossPolicy = OfficeLossPolicy.Fail
    });
    Console.WriteLine($"{report.Diagnostics.Count} diagnostics");
}

using (OdsDocument source = OdsDocument.Load("budget.ods"))
using (ExcelDocument converted = source.ToExcel()) {
    converted.Save("budget.xlsx");
}
```

The Excel adapter maps worksheets, typed values, formulas (translated structurally between A1 and OpenFormula syntax), hyperlinks, comments, merges, row and column layout, named ranges, number formats, a basic style subset, common validations, charts with a second axis or depth, and pivot tables with several values, filters and groups. `ExcelOdsExportOptions` and `OdsExcelExportOptions` bound rows, columns and converted cells; content outside those limits is reported as `Skipped`.

### PowerShell

```powershell
$options = New-OfficeExcelOdsOptions -IncludeBasicStyles -MaxRows 10000 -MaxColumns 100
Convert-OfficeDocument -Path ./report.xlsx -OutputPath ./report.ods -Options $options
Convert-OfficeDocument -Path ./budget.ods -OutputPath ./budget.xlsx
```

### CLI

```sh
officeimo convert report.xlsx report.ods
officeimo convert budget.ods budget.xlsx
```

## Convert PowerPoint to ODP and back

### C#

```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;

using (PowerPointDocument deck = PowerPointDocument.Load("deck.pptx")) {
    deck.SaveAsOdp("deck.odp");
}

using (OdpDocument source = OdpDocument.Load("slides.odp")) {
    OfficeConversionReport report = null!;
    using PowerPointDocument converted = source.ToPowerPoint(new() { OnReport = r => report = r });
    converted.Save("slides.pptx");
    report.ThrowIfLoss();   // fail the job if anything was approximated or dropped
}
```

The PowerPoint adapter maps slide size and order, hidden slides, text boxes and runs, images and crops, tables, basic shapes, solid backgrounds, common transitions, speaker notes, and master and layout associations with common placeholder roles.

### PowerShell

```powershell
$options = New-OfficePowerPointOdpOptions -NoSpeakerNotes
Convert-OfficeDocument -Path ./deck.pptx -OutputPath ./deck.odp -Options $options
```

### CLI

```sh
officeimo convert deck.pptx deck.odp
officeimo convert slides.odp slides.pptx
```

## Reject conversions that lose content

Set `LossPolicy = OfficeLossPolicy.Fail` on the adapter options to make a conversion throw instead of returning a lossy result. It rejects documented approximations too. To accept those, keep the default `Report` and check the report the conversion returned: `(report as OdfConversionReport)?.RequireNoSkippedOrUnsupported()`.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

var options = new OdtWordExportOptions { LossPolicy = OfficeLossPolicy.Fail };

using OdtDocument source = OdtDocument.Load("contract.odt");
try {
    using WordDocument word = source.ToWord(options);
    word.Save("contract.docx");
} catch (Exception exception) {
    Console.WriteLine("Not converted: " + exception.Message);
}
```

### PowerShell

```powershell
Convert-OfficeDocument -Path ./contract.odt -OutputPath ./contract.docx -FailOnLoss
```

### CLI

```sh
officeimo convert contract.odt contract.docx --require-no-loss
```
