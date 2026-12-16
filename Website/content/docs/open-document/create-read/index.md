---
title: "Create and Read ODT, ODS and ODP Files"
description: "Create OpenDocument text, spreadsheet and presentation files, read their content, edit them in place, and open password-protected files."
order: 39
verified: 2026-11-14
commands:
  - officeimo read
packages:
  - OfficeIMO.OpenDocument
cmdlets:
  - New-OfficeOpenDocument
  - Open-OfficeOpenDocument
  - Add-OfficeOpenDocumentHeading
  - Add-OfficeOpenDocumentParagraph
  - Add-OfficeOpenDocumentSheet
  - Set-OfficeOpenDocumentCell
  - Add-OfficeOpenDocumentSlide
  - Add-OfficeOpenDocumentTextBox
related:
  - /docs/open-document/
  - /docs/open-document/convert-office/
  - /docs/open-document/convert-pdf/
  - /docs/security/sign-documents/
limits: Formula evaluation covers a bounded local subset of OpenFormula; external data, volatile functions and matrix formulas are not evaluated.
search_terms:
  - odt
  - ods
  - odp
  - libreoffice file
  - opendocument spreadsheet
  - opendocument presentation
---

`OfficeIMO.OpenDocument` reads and writes OpenDocument packages directly, with no LibreOffice or Office process. Use `OdtDocument` for text documents, `OdsDocument` for spreadsheets and `OdpDocument` for presentations. Each also reads and writes the flat XML variants (`.fodt`, `.fods`, `.fodp`).

## Create an ODT text document

### C#

<figure class="imo-docs-result"><a href="/images/docs/opendocument-text.webp" data-pf-media><img src="/images/docs/opendocument-text.webp" alt="An ODT service report with headings, a status table, an action list and a footnote" width="1009" height="637" loading="lazy" decoding="async" /></a><figcaption>The ODT file, shown through the PDF conversion.</figcaption></figure>

<!-- docs-picture: opendocument-text report.odt -->
```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;

using OdtDocument document = OdtDocument.Create();
document.PageLayout.Width = OfficeLength.Centimeters(21);
document.PageLayout.Height = OfficeLength.Centimeters(14.8);

OdtParagraph title = document.AddHeading("Service report, October 2026", 1);
title.Color = OfficeColor.Parse("#3E63DD");
document.AddParagraph("All services met their availability target. Two incidents were resolved within the agreed time.")
    .AddFootnote("Measured every minute from three locations.");

string[][] rows = [
    ["Service", "Availability", "Incidents", "Contact"],
    ["Customer portal", "99.98%", "1", "Maya Ellis"],
    ["Payments", "99.95%", "1", "Leon Brooks"],
    ["Reporting", "100%", "0", "Sofia Chen"]
];
OdtTable table = document.AddTable(rows.Length, rows[0].Length, "Availability");
for (int row = 0; row < rows.Length; row++) {
    for (int column = 0; column < rows[row].Length; column++) {
        OdtTableCell cell = table.Cell(row, column);
        cell.Text = rows[row][column];
        cell.Paragraphs[0].Bold = row == 0;
    }
}

document.AddHeading("Actions for November", 2);
OdtList actions = document.AddList(ordered: true);
actions.AddItem("Move the payments health check to the new region");
actions.AddItem("Rehearse the portal restore");

OdtParagraph link = document.AddParagraph("Recovery steps are in ");
link.AddHyperlink("the runbook", "https://example.com/runbook");

document.Save("report.odt");
```

### PowerShell

```powershell
New-OfficeOpenDocument -Path ./report.odt {
    Add-OfficeOpenDocumentHeading -Text 'Service report' -Level 1
    Add-OfficeOpenDocumentParagraph -Text 'All services are available.' -Bold
}
```

## Create an ODS spreadsheet

Cells are typed. In C#, rows and columns count from 0; in PowerShell they count from 1. `Text`, `Number`, `Decimal`, `Boolean`, `Date` and `Percentage` write the matching OpenDocument value type. Formulas use OpenFormula syntax, and `Recalculate` fills their cached values.

### C#

```csharp
using OfficeIMO.OpenDocument;

using OdsDocument workbook = OdsDocument.Create();
OdsSheet sheet = workbook.AddSheet("Budget");
sheet.Cell(0, 0).Text("Item");
sheet.Cell(0, 1).Text("Amount");
sheet.Cell(1, 0).Text("Hosting");
sheet.Cell(1, 1).Decimal(1200m);
sheet.Cell(2, 0).Text("Licenses");
sheet.Cell(2, 1).Decimal(850m);
sheet.Cell(3, 0).Text("Total");
sheet.Cell(3, 1).Formula = "of:=SUM([.B2:.B3])";

OdsRecalculationReport calculation = workbook.Recalculate();
Console.WriteLine($"{calculation.FailedCells} formulas failed");

workbook.Save("budget.ods");
```

`AddValidation`, `AddChart` and named ranges are also available; see the [package README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.OpenDocument/README.md) for the full spreadsheet surface.

### PowerShell

```powershell
New-OfficeOpenDocument -Path ./budget.ods {
    Add-OfficeOpenDocumentSheet -Name 'Budget' -Content {
        Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Item'
        Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value 'Amount'
        Set-OfficeOpenDocumentCell -Row 2 -Column 1 -Value 'Hosting'
        Set-OfficeOpenDocumentCell -Row 2 -Column 2 -Value 1200
    }
}
```

## Create an ODP presentation

Positions and sizes use `OfficeRect`, here in centimeters.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.OpenDocument;

using OdpDocument presentation = OdpDocument.Create();
OdpSlide slide = presentation.AddSlide("Summary");
slide.AddTextBox(new OfficeRect(OfficeLength.Centimeters(2), OfficeLength.Centimeters(1), OfficeLength.Centimeters(24), OfficeLength.Centimeters(3)), "Quarterly summary");
slide.AddTextBox(new OfficeRect(OfficeLength.Centimeters(2), OfficeLength.Centimeters(5), OfficeLength.Centimeters(24), OfficeLength.Centimeters(8)), "Revenue grew 12% over the previous quarter.");
slide.AddRectangle(new OfficeRect(OfficeLength.Centimeters(2), OfficeLength.Centimeters(14), OfficeLength.Centimeters(8), OfficeLength.Centimeters(2))).FillColor = OfficeColor.Parse("#D1E9FF");
slide.GetOrCreateSpeakerNotes().AddParagraph("Mention the new region.");

presentation.Save("summary.odp");
```

### PowerShell

```powershell
New-OfficeOpenDocument -Path ./summary.odp {
    Add-OfficeOpenDocumentSlide -Name 'Summary' -Content {
        Add-OfficeOpenDocumentTextBox -Text 'Quarterly summary' -Left 2cm -Top 1cm -Width 24cm -Height 3cm
    }
}
```

## Read an existing file

### C#

```csharp
using OfficeIMO.OpenDocument;

using (OdtDocument text = OdtDocument.Load("report.odt")) {
    foreach (OdtParagraph paragraph in text.Paragraphs) Console.WriteLine(paragraph.Text);
    foreach (OdtTable table in text.Tables) Console.WriteLine($"table with {table.Rows.Count} rows");
}

using (OdsDocument workbook = OdsDocument.Load("budget.ods")) {
    foreach (OdsSheet sheet in workbook.Sheets) {
        if (sheet.UsedRange is not OdsUsedRange used) continue;
        for (long row = used.FirstRow; row <= used.LastRow; row++) {
            var cells = new List<string>();
            for (long column = used.FirstColumn; column <= used.LastColumn; column++) {
                cells.Add(sheet.Cell(row, column).Text);
            }
            Console.WriteLine($"{sheet.Name}: {string.Join(" | ", cells)}");
        }
    }
}

using (OdpDocument presentation = OdpDocument.Load("summary.odp")) {
    foreach (OdpSlide slide in presentation.Slides) {
        foreach (OdpTextBox box in slide.Shapes.OfType<OdpTextBox>()) {
            Console.WriteLine($"{slide.Name}: {string.Join(" ", box.Paragraphs.Select(p => p.Text))}");
        }
    }
}
```

When you do not know the kind in advance, `OdfDocument.Load(path)` returns the matching `OdtDocument`, `OdsDocument`, `OdpDocument` or `OdgDocument`. Loading is bounded: `OdfLoadOptions` limits package size, entry count, expansion ratio and XML depth, and the library never runs scripts, macros or external links.

### CLI

```sh
officeimo read report.odt
officeimo read budget.ods --target json --output budget.json
```

## Edit a file and keep the rest of the package

Typed objects stay backed by the source XML. An edit rewrites only its owning XML part; untouched entries, unknown XML and vendor extensions keep their original bytes. The save report lists what was rewritten and what could not be carried.

### C#

```csharp
using OfficeIMO.OpenDocument;

using OdtDocument document = OdtDocument.Load("input.odt");
document.Paragraphs[0].Text = "Updated title";
document.AddParagraph("Reviewed and approved.");

OdfSaveReport result = document.Save("output.odt", new OdfSaveOptions {
    CompatibilityProfile = OdfCompatibilityProfile.PreserveSource
});

foreach (string entry in result.RewrittenEntries) Console.WriteLine("rewritten " + entry);
foreach (string entry in result.LossyEntries) Console.WriteLine("lossy " + entry);
```

New documents use ODF 1.4. Set `CompatibilityProfile = OdfCompatibilityProfile.Odf13` when a consumer needs ODF 1.3. Changing a signed package fails by default, because saving would invalidate its signatures.

### PowerShell

```powershell
Open-OfficeOpenDocument -Path ./input.odt -Content {
    Add-OfficeOpenDocumentParagraph -Text 'Reviewed and approved.'
}
```

## Open and save password-protected files

ODF password encryption is built in and does not need `OfficeIMO.Security`. Output uses AES-256-CBC with per-entry PBKDF2 keys. The password is used only for the current load or save and is not kept.

### C#

```csharp
using OfficeIMO.OpenDocument;

string password = Environment.GetEnvironmentVariable("ODF_PASSWORD") ?? throw new InvalidOperationException("Set ODF_PASSWORD.");

using OdtDocument document = OdtDocument.Load("protected.odt", new OdfLoadOptions { Password = password });
document.AddParagraph("Updated while decrypted in memory.");
document.Save("protected-updated.odt", new OdfSaveOptions {
    Encryption = new OdfEncryptionOptions { Password = password }
});
```

A missing or wrong password throws `OfficePasswordException`; its `Reason` says which. Saving an encrypted source without `Encryption` also fails, so protection is never removed by accident; set `EncryptionHandling = OdfEncryptionHandling.Remove` to write plaintext on purpose.

### PowerShell

```powershell
$document = Open-OfficeOpenDocument -Path ./protected.odt -Password (Read-Host -AsSecureString)
$document.Paragraphs[0].Text
Close-OfficeOpenDocument -Document $document
```
