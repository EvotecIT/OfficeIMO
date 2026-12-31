# OfficeIMO.Pdf.Word

Reconstruct editable Word documents or visual page images from supported PDF content.

```sh
dotnet add package OfficeIMO.Pdf.Word
```

## Import semantic PDF content into Word

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Pdf.Word;

PdfDocument pdf = PdfDocument.Load("packet.pdf");
OfficeConversionReport report = null!;
using WordDocument word = pdf.ToWord(new PdfWordExportOptions { OnReport = r => report = r });
word.Save("packet.docx");

foreach (var warning in report.Diagnostics) {
    Console.WriteLine($"{warning.Code}: {warning.Message}");
}
```

The semantic import path preserves document metadata, page breaks, headings, paragraphs, lists, detected run color/size/emphasis, logical tables, safe URI hyperlinks, supported internal destination links, embedded images, form-widget placeholders, and conversion diagnostics when those structures are available in the PDF logical model. `ReadingOrder` defaults to `Logical`, so semantic items follow the core engine's crop-, rotation-, spanning-band-, and column-aware order. Editable output also retains each source page's physical size, uses a 36-point page margin, suppresses extra paragraph spacing in dense source content, preserves detected table-column proportions, and positions images that lie behind text relative to the page, except on rotated pages. These defaults improve business-document reconstruction, but they do not turn semantic import into fixed-layout page recreation or Microsoft Word rendering parity.

Running headers and footers that the PDF marks as page artifacts become Word headers and footers, with page numbers as `PAGE` and `NUMPAGES` fields. Page numbers that start at another number or use Roman numerals restart the numbering of their section. Word counts its own pages from there, so when a page needs more room in Word than in the PDF, later numbers can be ahead of the printed ones. Pages with different running text get their own section, and a book's left and right pages share one pair of odd and even headers and footers. Tagged footnotes become native Word footnotes, including notes that continue on the next page. Where the PDF tags paragraphs, those tags decide where one paragraph ends and the next starts. Set `ImportHeadersAndFooters = false` to leave the running text out; the report then lists what was omitted.

Text columns become Word columns in a section of their own, so a page can mix a heading or table across the page with columns below it; columns of only one or two lines stay ordinary text. Words that the PDF splits at the end of a line are joined where the other words of the document show that the hyphen isn't part of them. Columns need `PreservePageBreaks`, `PreserveSourcePageSize` and the logical `ReadingOrder`, which are the defaults.

Set `PreserveSourcePageSize`, `PreserveCompactSourceSpacing`, or `PreserveImagePlacementPosition` to `false` when normal Word flow is more useful than the corresponding source geometry. `EditablePageMargin` controls the source-sized section margin. Source page sizes require `PreservePageBreaks = true` when more than one PDF page is imported.

For selected pages, Fast versus Structured reconstruction, or custom semantic budgets, pass the canonical read settings through the import options:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
OfficeConversionReport report = pdf.SaveAsWord(
    "packet-selection.docx",
    new PdfWordExportOptions {
        ReadOptions = new PdfLoadOptions {
            PageSelector = OfficePageSelector.Parse("1-3,5"),
            LayoutOptions = new PdfTextLayoutOptions { ForceSingleColumn = true },
            Pipeline = new PdfUnderstandingPipelineOptions { MaxPages = 5 }
        }
    });
```

`ReadOptions` is used only when the source is an opened `PdfDocument`. Accepted recognition content can be converted directly through the front door, preserving its detected tables and word geometry.

For table-only recovery, use the same façade with the explicit profile:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.Word;
pdf.SaveAsWord(
    "statement-tables.docx",
    PdfWordExportOptions.CreateTablesOnly());
```

## What it imports

- Parser-supported PDF metadata, page breaks, headings, paragraphs, lists, logical tables, safe URI hyperlinks, supported internal destination links, complete image-file payloads with transparency-mask fidelity metadata, supported `ImageMask` stencil streams, color-key masked simple and `Indexed` streams, Decode-aware soft-mask-capable simple `DeviceGray`/`DeviceRGB`/basic-converted `DeviceCMYK` streams, basic `ICCBased` N=1/3/4 streams, and Decode-aware soft-mask-capable `Indexed` palette PDF image streams into editable `.docx` content when their filters are supported.
- Form-widget placeholders, and conversion-report diagnostics for images that cannot be carried over, instead of silently dropping unsupported objects.
- Page-range filtered imports through `PdfDocument.Read(new PdfLoadOptions { PageSelector = ... })`.
- Active hyperlink reconstruction for absolute `http`, `https`, and `mailto` URI annotations through `PdfWordExportOptions.ImportUriLinks` and `PdfWordExportOptions.AllowedHyperlinkUriSchemes`.
- Internal PDF destination reconstruction through `PdfWordExportOptions.ImportInternalLinks`, mapping supported page and named destinations to Word bookmarks and anchor hyperlinks.
- Native image embedding through `PdfWordExportOptions.ImageImport`; complete image files, supported `ImageMask` stencil streams, color-key masked simple and `Indexed` streams, Decode-aware soft-mask-capable simple 8-bit `DeviceGray`/`DeviceRGB`/basic-converted `DeviceCMYK` streams, basic `ICCBased` N=1/3/4 streams, and Decode-aware soft-mask-capable `Indexed` palette streams are embedded when their filters are supported. Fully transparent and unplaced resources are suppressed. An axis-aligned rectangular clip that contains the image, or trims it by less than half a source pixel, keeps the image whole; a rectangular clip that cuts deeper crops the picture to its visible pixels. Rotated and mirrored images keep their angle as Word picture rotation and flip. Sheared images, images clipped across their rotated sides, and pages painted from hundreds of rotated pieces are reported instead. Images whose non-rectangular or text clips, placement soft masks, unresolved source transparency masks, or unsupported blend modes could expose hidden source pixels are not embedded; the report records a typed omission and the document body gets no text for them. `PdfWordImageImport.EmbeddedWithPlaceholders` adds an editable marker paragraph for each of them instead. Supported opacity is mapped to native Word picture transparency.
- Per-operation import findings through `OfficeConversionReport.Diagnostics`. `HasLoss` and `ThrowIfLoss()` use typed approximation, omission, and failure evidence even when a diagnostic is informational. The table-only profile reports visible text outside detected tables as `pdf-text-content-not-imported` instead of treating an intentionally narrow extraction as lossless.

## Visual pages

For a PDF whose page appearance matters more than editability, use visual pages:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;

var pdf = PdfDocument.Load("source.pdf");
var options = PdfWordExportOptions.CreateVisualPages();
options.PageImages.Scale = 1.5; // 144 DPI
options.ReadOptions = new PdfLoadOptions {
    PageSelector = OfficePageSelector.Parse("1-3,5")
};
pdf.SaveAsWord("visual-pages.docx", options);
```

Each selected page becomes an image on a Word section with the source page's physical dimensions. Text, links, and form fields are not editable in this mode. Rendering uses the managed PDF engine and reports its limitations. The default limits are 100 pages, 64 million pixels per page, and 256 MB of encoded page images; Word pages larger than 22 inches in either dimension are rejected. Use the default `EditableContent` mode to reconstruct supported text, tables, and images as Word objects.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Pdf.Word` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
