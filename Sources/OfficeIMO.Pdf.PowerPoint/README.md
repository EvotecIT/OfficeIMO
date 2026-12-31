# OfficeIMO.Pdf.PowerPoint

Reconstruct PowerPoint content from supported PDF pages.

```sh
dotnet add package OfficeIMO.Pdf.PowerPoint
```

## Import PDF pages

The general PDF route reconstructs supported page content as native slide objects. This is a new semantic projection, not recovery of the original slide deck: unsupported or ambiguous content remains explicit in the conversion report.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("handout.pdf");
OfficeConversionReport report = pdf.SaveAsPowerPoint("handout-editable.pptx");

foreach (OfficeDiagnostic finding in report.Diagnostics) {
    Console.WriteLine($"{finding.Code}: {finding.Message}");
}
```

Use the explicit visual profile when a page image is the intended result. Each image is movable and resizable, but text, vectors, charts, and tables inside it are not editable:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.PowerPoint;
var visual = PdfPowerPointExportOptions.CreateVisualPages();
OfficeConversionReport visualReport = pdf.SaveAsPowerPoint(
    "handout-visual.pptx",
    visual);

foreach (OfficeDiagnostic finding in visualReport.Diagnostics) {
    Console.WriteLine($"{finding.Code}: {finding.Message}");
}
```

This is a new semantic projection, not recovery of the original slide deck. Original charts, groups, themes, animations, notes, and authoring intent cannot be recovered reliably from arbitrary PDFs; omissions and simplifications remain explicit warnings. `OfficeConversionReport.HasLoss` and `ThrowIfLoss()` use typed approximation, omission, and failure evidence. Editable-content and visual-page modes therefore report their inherent reconstruction or non-editability instead of claiming lossless conversion.

The default editable mode writes the slide's one largest heading as its title, puts the paragraphs of a column into one text box, turns recognized bullets and numbers into native PowerPoint lists, and carries `http`, `https` and `mailto` links and links between imported pages onto the text. Lines it cannot group safely stay in text boxes of their own. Text that needs more room than on the page, because its font is replaced by a wider one, shrinks to fit its box.

Text, pictures and shapes are stacked in the order the page paints them, and a picture or fill behind the whole page stays behind everything else. Pictures keep their crop, round outline and rotation, and paths become freeform shapes with their fill, line and opacity. Drawn content that PowerPoint has no editable form for, such as a gradient with a soft mask, is kept as a transparent picture in its place, and the report counts these as `pdf-vector-figure-rasterized`. Text whose letters the PDF doesn't name, such as some chart labels, stays visible in such a picture and counts as `pdf-text-not-reconstructed`.

A table becomes a PowerPoint table when its rows and columns are certain and it fits its place on the page. Otherwise its text is placed line by line as on the page, and the report says so as `pdf-table-placed-as-text`. A thin line drawn under or through text becomes underlined or struck text.

Slides take the size of the first PDF page, and with it the original font sizes, when that page fits PowerPoint's 1 to 56 inch range. Set `KeepSourcePageSize = false` to scale them so the longer side is 10 inches:

```csharp
pdf.SaveAsPowerPoint("handout.pptx", new PdfPowerPointExportOptions { KeepSourcePageSize = false });
```

Use hybrid mode when the original page must remain visible while detected tables stay editable. Row and column caps split a large overlay across duplicate visual-page slides, and each overlay keeps the same centered, aspect-preserving page geometry as its background:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.PowerPoint;
var hybrid = PdfPowerPointExportOptions.CreateHybrid();
hybrid.MaxRowsPerSlide = 18;
hybrid.MaxColumnsPerSlide = 6;

OfficeConversionReport hybridReport = pdf.SaveAsPowerPoint(
    "handout-hybrid.pptx",
    hybrid);

Console.WriteLine($"Editable table segments: {hybridReport.ItemsWritten}");
Console.WriteLine($"Visual-only page content: {hybridReport.HasLoss}");
```

Use editable-table mode when detected data is more important than page appearance:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.PowerPoint;
var options = PdfPowerPointExportOptions.CreateEditableTables();
options.ReadOptions = new PdfLoadOptions {
    Profile = PdfReadProfile.Structured,
    PageSelector = OfficePageSelector.Parse("1-3")
};
options.MaxRows = 400;
options.MaxRowsPerSlide = 18;
options.MaxColumnsPerSlide = 6;
options.TableContinuation = new PdfLogicalTableContinuationOptions { MergePageContinuations = true };

OfficeConversionReport report = pdf.SaveAsPowerPoint(
    "financial-statement-tables.pptx",
    options);

foreach (OfficeDiagnostic finding in report.Diagnostics) {
    Console.WriteLine($"{finding.Code}: {finding.Message}");
}

Console.WriteLine($"Non-table page content detected: {report.HasLoss}");
```

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 1 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Pdf.PowerPoint` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
