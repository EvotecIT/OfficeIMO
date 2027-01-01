# OfficeIMO.Pdf guide

This guide shows every `OfficeIMO.Pdf` workflow with an example. Installation and the shortest examples are in the [package README](../Sources/OfficeIMO.Pdf/README.md); exact coverage and known limits are in [PDF current state](officeimo.pdf.current-state.md).

## Embedded fonts and color emoji

Embedded fonts follow their OS/2 `fsType` licence, read the least restrictive way when several permissions are set. A font that forbids embedding or allows only bitmaps is never embedded: writing a document that uses it as a registered font family throws `NotSupportedException`, and an installed fallback face like that is skipped. A font that forbids subsetting is embedded whole.

Color emoji fonts keep their color. Text in a run with COLR glyphs (Segoe UI Emoji), SVG glyphs or CBDT/sbix PNG glyphs is written as invisible, searchable text, and each glyph's color layers or image are painted at the same position, so extraction and `ActualText` return the exact source. The artwork follows the text's rotation and skew, including in text watermarks, and translucent palette colors keep their alpha. COLR v1 and SVG glyphs keep their gradients, clips and blend modes as vector artwork (an SVG clip path is applied when it holds one shape); additive ("plus") compositing is painted as ordinary layering, and the "atop" and "xor" modes are approximate where both layers are translucent.

Mathematical letters and digits (U+1D400–U+1D7FF, such as `𝑎` or `𝐁`) that no available font covers are written as the base letter or digit in italic or bold, the way the character is styled, so an equation's linear text doesn't stop the document. A font that covers them keeps the original characters.

## Read a few pages of a large PDF

For a large, stable PDF when you only need a few pages, load it with `new PdfLoadOptions { InputMode = PdfInputMode.Seekable }`. Set `InputLength` as well to read a PDF embedded in a larger stream, starting at the stream's current position.
Initial admission scans the complete PDF with a bounded read cache. Later page reads fetch the
encoded ranges they need. Saving, fingerprinting and operations that need the exact source read
the complete PDF. The library holds a path open until disposal when the operating system can
exclude writes. Otherwise the path overload takes a bounded snapshot.

Pass a seekable stream at the start of the PDF, with a length when it occupies part of a larger
stream. Keep the input available and unchanged until the document is disposed. The document
preserves the stream position during its reads.

## Rendering with ICC output profiles

Pages with a supported destination ICC output profile and explicit transparency are composited before relative-colorimetric soft proofing. Their per-page reports include `render.colorspace.icc-output-intent-post-composition` as supported. SVG embeds the proofed raster surface; text extraction and the retained drawing scene keep their text and geometry. Other color-profile and transparency limitations remain diagnostic-driven; see the [producer corpus](../Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Rendering/OutputIntent/SOURCE.md) for the qualified cases.

## Extract PDF assets

```csharp
using var pdf = PdfDocument.Load("artwork.pdf");
IReadOnlyList<string> files = pdf.ExtractAssets("artwork-assets");
```

The new folder contains distinct images and embedded font programs, ICC profiles and an SVG for each page. Open `report.html` to browse the files and see image placement DPI, page boxes in millimetres, spot colorants and font subset status. `report.json` contains the same inventory in a machine-readable form.

Supported image soft masks are saved as RGBA PNGs by default. Pass `CompositeSoftMasks = false` in `PdfAssetExtractionOptions` to use the ordinary image extraction formats. Standalone TrueType and OpenType programs with unusable names receive a repaired name table. Font subsets keep the glyphs the PDF embedded, and raw CFF and Type 1 programs keep their decoded bytes.

Use `ExtractAssetsTo` to open a stream for each bundle file, or `ExtractEmbeddedFonts` to save the fonts alone. The same extraction is available in the browser. [Extract PDF assets](https://officeimo.com/browser/extract-pdf-assets/)

## Find your task

| I want to | Go to |
| --- | --- |
| Build a report, invoice or form | [Create PDFs](#create-pdfs), [rich report layout](#rich-report-layout), [page setup](#page-setup-watermarks-and-metadata) |
| Control fonts, spacing and tables | [Text and fonts](#text-and-fonts), [tables](#tables) |
| Read text, tables, images or attachments | [Read and inspect](#read-and-inspect) |
| Check a file before changing it | [Inspect before automating](#inspect-before-automating) |
| Merge, split, rotate or reorder pages | [Organize pages](#organize-pages), [split and extract](#split-and-extract-pages) |
| Stamp, watermark or edit existing text and images | [Stamp and watermark](#stamp-and-watermark-an-existing-pdf), [edit text](#search-and-edit-existing-page-text) |
| Fill, flatten or add form fields | [Forms](#forms) |
| Protect, unlock or sign a PDF | [Security and signatures](#security-and-signatures) |
| Remove sensitive content | [Redaction](#redaction), [remove hidden data before sharing](#remove-hidden-data-before-sharing) |
| Render pages or compare two PDFs | [Render and compare](#render-and-compare) |
| Snapshot-test PDFs your code generates | [Snapshot-test generated PDFs](#snapshot-test-generated-pdfs) |
| Produce PDF/A, PDF/UA, PDF/X or Factur-X | [Compliance](#compliance) |
| Convert to or from Word, Excel, PowerPoint or HTML | [Convert](#convert) |
| Run in a service, browser or container | [Deploy](#deploy) |

For complete documents to start from, see the [PDF samples](https://officeimo.com/showcase/pdf/): an invoice, a Factur-X invoice, a sales report, a contract, a form, a shipping label and more, each one a single C# program in [`Build/DocumentationExamples/PdfGallery`](../Build/DocumentationExamples/PdfGallery). For longer workflows, see the [weekly brief](../Sources/OfficeIMO.Examples/Showcase/Workflows/WeeklyBrief.cs) and [equipment inspection](../Sources/OfficeIMO.Examples/Showcase/Workflows/EquipmentInspection.cs). They create a report with embedded fonts and tags, and an editable form with a permanent record. The [examples guide](../Sources/OfficeIMO.Examples/README.md#run) shows how to run each workflow.

## Create PDFs

<!-- powerforge:code source="Build/DocumentationExamples/Pdf/Program.cs" region="Create" -->
```csharp
using OfficeIMO.Pdf;

PdfDocument review = PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Service review")
        .Paragraph("All scheduled checks passed. Two follow-ups remain open.")
        .Table(new[] {
            new[] { "Task", "Owner", "Due" },
            new[] { "Rotate certificates", "Platform", "4 Nov" } })));
review.UpdateProperties(new PdfDocumentProperties { Title = "Service review", Author = "Operations" });
review.Save("Service-review.pdf");
```
<!-- /powerforge:code -->

`PdfDocument.Create` builds a document from one flow builder: headings, paragraphs, lists, tables, images, drawings and form fields all live on `PdfContentBuilder`, whether you add them to the document, a page, a column or a reusable component. `PdfCreateOptions` sets the page size, theme, fonts, tagging and compliance profile. Margins follow the `Modern` theme unless `PdfCreateOptions.Theme` names another.

### Write a generated PDF

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument.Create(pdf => pdf.Page(page => page
        .Header(h => h.Alignment(OfficeAlignment.Center).Text("Service report"))
        .Footer(f => f.Alignment(OfficeAlignment.Right).Text("Page {page} of {pages}"))
        .Content(layout => layout.Item(content => content
            .H1("Service report")
            .Paragraph(p => {
                p.AddText("Generated ");
                p.AddText(DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm 'UTC'")).Bold();
                p.AddText(" with first-party PDF primitives.");
            })
            .Table(new[] {
                new[] { "System", "Status", "Owner" },
                new[] { "Identity", "Green", "Operations" },
                new[] { "Messaging", "Yellow", "Exchange" }
            })))), new PdfCreateOptions {
            PageSetup = {
                Size = OfficePageSizes.A4,
                Margins = { Left = OfficeIMO.OfficeLength.Centimeters(1.6), Top = OfficeIMO.OfficeLength.Centimeters(1.6), Right = OfficeIMO.OfficeLength.Centimeters(1.6), Bottom = OfficeIMO.OfficeLength.Centimeters(1.6) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = OfficeIMO.OfficeLength.Points(10),
            Properties = { Title = "Service report", Author = "OfficeIMO", Subject = "Generated PDF" }
        })
    .Save("service-report.pdf");
```

Metadata, bookmark titles, link descriptions and logical text use PDFDocEncoding or UTF-16. Standard-font paint uses the font encoding separately. Page extraction and rewriting retain original parsed string bytes, including binary image palettes.

Generated headers and footers can combine literal text, visually styled runs, and styled page tokens. The same builder is available for the default, first-page, and even-page variants:

```csharp
PdfDocument.Create(pdf => pdf.Page(page => page
    .Header(header => header
        .Text(text => text
            .Run(PdfTextRun.Create("Confidential ", OfficeColor.FromRgb(180, 0, 0)).Bold())
            .Text("- page ")
            .CurrentPage(PdfTextRun.Create(string.Empty).Italic())
            .Text(" of ")
            .TotalPages(PdfTextRun.Create(string.Empty).Italic()))
        .FirstPageText(text => text.Run(PdfTextRun.Create("Confidential cover").Bold()))
        .EvenPagesText(text => text.Run(PdfTextRun.Create("Confidential even page").Underline())))
    .Content(layout => layout.Item(content => content
        .Paragraph(p => p.AddText("Generated report body."))))))
    .Save("styled-header.pdf");
```

Styled header/footer runs support fonts, size, color, highlighting, underline, strike, and baseline changes. Use the existing header/footer image and shape methods for visuals; interactive links and inline elements are intentionally kept out of text runs. Authored header/footer content that enters margins or overlaps another zone is preserved instead of rejected; attach a `PdfConversionReport` with `ReportDiagnosticsTo(...)` when the host needs structured overflow or clipping warnings.

Use `DocumentPages()` or `DocumentPages(style)` for a page count across all document sections. `TotalPages()` retains the count for the current numbering section. Literal text segments keep braces and page-token-like text unchanged.

### Rich report layout

```csharp
PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Operational summary")
        .Paragraph(p => {
            p.AddText("Generated ");
            p.AddText(DateTime.Today.ToString("yyyy-MM-dd")).Bold();
            p.AddText(" with links, lists, panels, and tables.");
        })
        .List(new[] {
            "No runtime package dependencies", "Word-like document flow", "Reusable PDF primitives for adapters"
        })
        .Panel(panel => panel
            .H2("Review note")
            .Paragraph(p => p.AddText("Keep polished report designs in samples; keep reusable primitives in the engine.")))
        .Table(new[] {
            new[] { "Area", "Status" },
            new[] { "Layout", "Ready" },
            new[] { "Reading", "Evolving" }
        })))
    .Save("summary.pdf");
```

### Reusable business recipes

```csharp
var invoice = new PdfInvoiceComponent(
    invoiceNumber: "INV-42",
    issueDate: DateTime.Today,
    seller: new PdfInvoiceParty("Seller Ltd", new[] { "Tax ID 123" }),
    customer: new PdfInvoiceParty("Customer Ltd"),
    lines: new[] { new PdfInvoiceLine("Engineering", 2M, 50M, taxRate: 0.20M) },
    currencyCode: "EUR");

PdfDocument.Create(pdf => pdf.Content(content => content
        .Component(new PdfReportComponent("Delivery summary", "All checks passed."))
        .Component(invoice)))
    .Save("delivery-pack.pdf");
```

These recipes compose normal flow, table, and panel primitives. `IPdfContextComponent` uses the existing deferred replay path when content must react to the live page number; it does not introduce another layout engine.

### Heading levels

`document.Content.Heading(level, text)` accepts authored heading levels from 1 through 9 in document, page, column and container flow. The `H1`, `H2` and `H3` shortcuts retain their existing presets. Deeper headings accept the same `PdfHeadingStyle` overrides. Enable tagged output with `new PdfCreateOptions().EnableTaggedPdfCatalogMarkers()` when creating the document to retain explicit numeric levels during semantic reading, including skipped levels. Levels 7–9 use `H7`–`H9` tags mapped to the standard `H6` role. Bookmarks preserve the parent-child hierarchy; without tags, semantic reading uses their nesting depth and cannot recover skipped numeric levels.

### Themes and page layout

Page margins follow `PdfCreateOptions.Theme` (Modern by default). Setting an individual margin or `Margins` overrides those sides; cloning the options preserves the distinction between theme defaults and explicit values. The default list style leaves half an em between its marker and text. Set `PdfListStyle.MarkerGap` to choose a different gap.

A single flow spacer is limited to 1,000 page or column traversal steps and cannot exceed 1,000 configured page heights. Larger spacing fails with `InvalidDataException`. Set `MaxGeneratedPages` when the total output page count also needs a limit.

### Page setup, watermarks, and metadata

```csharp
PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Draft report")
        .Paragraph(paragraph => paragraph.AddText("This document uses page-level options instead of post-processing."))),
    new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(OfficeIMO.OfficeLength.Centimeters(21), OfficeIMO.OfficeLength.Centimeters(29.7)),
                Orientation = OfficePageOrientation.Portrait,
                Margins = { Left = OfficeIMO.OfficeLength.Centimeters(1.5), Top = OfficeIMO.OfficeLength.Centimeters(1.5), Right = OfficeIMO.OfficeLength.Centimeters(1.5), Bottom = OfficeIMO.OfficeLength.Centimeters(1.5) }
            },
            Watermark = new PdfWatermarkOptions {
                Text = "DRAFT",
                Opacity = 0.12,
                Rotation = -35
            },
            Properties = { Title = "Draft report", Author = "OfficeIMO" }
        })
    .Save("draft.pdf");
```

For facing-page layouts, set `PdfCreateOptions.PageSetup.MirrorMargins = true` or use `page.MirrorMargins()` in a section. The authored left and right margins apply to odd visible page numbers and swap on even numbers. `PageNumberStart` restarts that parity. Flow content follows the current page frame, including automatic continuation through paragraphs, tables, lists, columns, and padded elements. Canvas coordinates remain absolute.

Use `page.StartOnPageParity(PdfPageParity.Odd)` or `Even` to pad a later section with a blank page when its physical page index has the wrong parity. Pass `useContinuingPageNumber: true` to choose parity from the preceding section's continuing page number; the new section's `PageNumberStart` applies after padding. The equivalent options are `PageStartParity` and `UseContinuingPageNumberForStartParity`. The first section starts without padding. `content.PageBreak(preserveEmptyPage: true)` preserves an empty page when explicit breaks are consecutive. The parameterless overload skips empty pages.

### Header and footer content

Headers and footers can contain the same bounded paragraph, table, image and drawing flow used by the document body. `Content`, `FirstPageContent` and `EvenPagesContent` select a story for each page and reserve body space from its measured height. Distances and the optional `bodyGap` are in points from the top or bottom page edge. Repeated image payloads are shared across pages and pagination passes. During layout, including pagination stabilization, running content retains at most 128 MiB of distinct encoded image bytes, prepared streams and image masks; exceeding this limit throws `InvalidDataException`. This bounds retained layout assets; transient callback/decoder allocations and opt-in image optimization or PDF/X conversion during serialization use their own policies.

```csharp
var document = PdfDocument.Create(document => document.Page(page => {
    page.Header(header => header.Content(content => content
        .Table(new[] { new[] { "Project", "Status" }, new[] { "Migration", "Active" } }),
        distanceFromEdge: OfficeLength.Points(18), bodyGap: OfficeLength.Points(6)));
    page.Footer(footer => footer.Content(context => content => content
        .Paragraph(paragraph => paragraph.AddText($"Page {context.PageNumber} of {context.DocumentPages}")),
        distanceFromEdge: OfficeLength.Points(18)));
    page.Content(content => content.Paragraph(paragraph => paragraph.AddText("Report content")));
}));
document.Save("report.pdf");
```

The page-context overload supplies visible and physical page numbers, section-relative page position, section and document page counts, and the current content width. `SectionPages` counts physical pages in the current page group independently of numbering restarts. `TotalPages` retains the existing `{pages}` meaning: the last visible number in the current numbering sequence. `FormatPageNumber` follows the configured number style or an explicit override. The factory must be deterministic because page totals can require pagination to stabilize. Running content cannot create pages: page breaks, page canvases, deferred content and other unbounded flow are rejected. The measured stories must leave positive space for the document body.

A kept block or indivisible fragment can advance to a later first/even/default running-story frame that has room for it. Each actual frame is measured through normal page and column transitions; future factories are not evaluated eagerly. Static frame cycles end with the normal fitting error. Searching arbitrary page-context factories requires a finite `MaxGeneratedPages` budget, and cancellation and page limits continue to apply.

Running stories are marked as pagination artifacts. Their fonts, images, drawing resources and links use the document's normal PDF resource owners. A later `Text` or `Zones` call replaces rich content for that variant.

### Page-associated footnotes

Define a note with the ordinary flow builder, then associate a styled reference run with that definition:

```csharp
using OfficeIMO.Pdf;

var document = PdfDocument.Create();
PdfFootnoteDefinition note = document.Content.DefineFootnote(
    body => body.Paragraph("1. Additional information about this paragraph."));
document.Content.Paragraph(paragraph => {
    paragraph.AddText("The report includes a page note");
    paragraph.AddRuns(new[] { PdfTextRun.Superscript("1").WithFootnoteReference(note) });
});
document.Save("report.pdf");
```

The reference and the first legal note fragment stay on the same page. Notes reserve space before later body content, can continue across pages, and retain rich paragraph text, inline images and links. Ordinary flow lists and decorated panels can also appear in note definitions. Their markers, borders, backgrounds and fragment boundaries pass through the shared note layout. Paragraph, list and panel keep constraints participate in choosing legal fragments; the fitting and continuation limits below still apply. References in split table rows attach to the page containing the actual reference fragment. Definitions belong to their document; each serialization has independent pagination state.

Eager inline tables can also appear in note definitions. Flat grids support horizontal spans, text-only vertical merges and rows that continue across pages. Each cell retains its own continuation position, so a shorter neighboring cell is not replayed while a longer cell continues. Vertically merged cells require flexible rows that allow page breaks and stay within the table's body-row region. Table headers retain the configured header-repetition policy.

`PdfFootnoteOptions.Placement` defaults to `BottomOfPage`, above any running footer. `BeneathText` places the note below the page's body text. The optional `Separator` and `ContinuationSeparator` callbacks capture ordinary flow content before the first note and continued notes respectively; the engine creates no separator when they are omitted. Visible numbering is authored text, so the reference and note can use the labels and formatting your application needs.

`ContinuationNotice` captures flow to place after the page's notes when note content continues to another page. Its measured height is reserved before accepting note fragments; the notice is painted only when content continues. By default, a complete or final note page reserves no notice space. Set `ReserveContinuationNoticeSpaceOnFinalPage = true` to retain that measured space even for a short note that fits on one page, while keeping the notice hidden there.

The first note admitted to a page selects that page's separator, notice and final-page reservation policy, including when table references are admitted in a different order from their source. Definitions capture the options and callback content when composed. Later changes to those options or retained builders do not change the definition.

Explicit page breaks and new-page section boundaries finish pending note continuations before starting the following content. Automatic pagination can resume body content on the page containing the final note fragment.

References can stand in text, multi-column flow and tables, including repeated header rows, rotated cells and positioned tables. A page that starts with columns spreads its notes over them below one separator; a page that starts with full-width text keeps full-width notes. A repeated header row prints its marks on each page and its notes on the first. A note that continues in a column or on a page of another width wraps again.

Page notes require statically authored references. `DeferredTable` batches and replayable `Deferred` callbacks cannot introduce note references; use ordinary tables or static `Flow` content for those references. Deferred content without note references can share pages with notes when it follows the same body-layout constraints.

Row composition, references in running stories or non-flow tables, recursive notes and unsupported note-flow constraints fail explicitly. Note tables and pictures that are wider than the column or page where the note continues fail as well. A reference and first note fragment that cannot fit in a fresh page body fail with a fitting error; `MaxGeneratedPages` also bounds continuation output.

Note tables do not support floating placement, captions, rotated cells, recursive references, form fields or viewports. Vertically merged cells do not support inline images, cell data bars or icons, fixed row heights, or rows that prohibit page breaks. Separator and continuation-notice callbacks cannot contain tables.

### Contents for authored bookmarks

Use `PdfTableOfContentsOptions.Entries` when a document already has bookmarks. Entries keep their authored order and hierarchy; the PDF layout engine resolves their page numbers after pagination, including content that wraps onto more pages. Omit `Entries` to keep the generated section-based contents.

```csharp
byte[] bytes = PdfDocument.Create()
    .Compose(document => document.Content(content => content
    .TableOfContents(new PdfTableOfContentsOptions {
        Entries = new[] { new PdfTableOfContentsEntry("Findings", "findings") }
    })
    .PageBreak()
    .Bookmark("findings")
    .H1("Findings")
    .Paragraph(paragraph => paragraph.AddText("Evidence and recommendations."))))
    .ToBytes();
```

### Sections, generated navigation, and bounded stream output

```csharp
var options = new PdfCreateOptions {
    PageContentMemoryLimitBytes = 4 * 1024 * 1024,
    ObjectBufferMemoryLimitBytes = 8 * 1024 * 1024
};

PdfDocument.Create(pdf => pdf.Content(content => content
        .TableOfContents()
        .Section("Summary", section => section
            .Element(element => element
                .Background(OfficeColor.FromRgb(248, 250, 252))
                .Border(OfficeColor.FromRgb(148, 163, 184))
                .Padding(OfficeInsets.Uniform(OfficeLength.Points(10)))
                .KeepTogether()
                .Content(summary => summary
                    .Paragraph(p => p.AddText("A styled, keep-together summary.")))))
        .Section("Details", section => section
            .Columns(columns => {
                columns.Paragraph(p => p.AddText("First column"));
                columns.ColumnBreak();
                columns.Paragraph(p => p.AddText("Second column"));
            }, new PdfMultiColumnOptions { ColumnCount = 2, Gap = OfficeLength.Points(18) }))), options)
    .Save("navigable-report.pdf");

```

Equal-width `Columns` balance their final page by default. Set `PdfMultiColumnOptions.BalanceTableRowLines = true` to allow a splittable table row to continue across balanced columns at legal cell paragraph boundaries. Fragment measurement includes cell padding and repeated headers and preserves fitting paragraph keep and widow rules. The default balances whole rows; set `BalanceLastPage = false` to fill column frames sequentially.

Use `ColumnDefinitions` to give sequential columns different widths and gutters:

```csharp
using var document = PdfDocument.Create();
document.Content.Columns(content =>
    content.Paragraph(paragraph => paragraph.AddText("Text flows through each column in order.")),
    new PdfMultiColumnOptions {
        BalanceLastPage = false,
        Gap = OfficeLength.Points(18),
        ColumnDefinitions = new[] {
            new PdfFlowColumn(PdfColumnWidth.Fixed(OfficeLength.Points(96)), gapAfter: OfficeLength.Points(24)),
            new PdfFlowColumn(PdfColumnWidth.Percent(25)),
            new PdfFlowColumn(PdfColumnWidth.Relative(1))
        }
    });
document.Save("columns.pdf");
```

Fixed widths and gutters use points. Percentages use the content width after gutters; relative weights divide the remaining width. `GapAfter` overrides `Gap` for the following gutter, and the final column has no following gutter. The definitions determine `ColumnCount`; an explicitly assigned count must match. Widths must leave positive space for every column. Automatic content-sized widths are unsupported. Unequal columns fill sequentially; final-page balancing applies to equal widths.

When columns begin partway down a page, table keep rules and minimum or fixed row heights can move content to the next full page. Kept tables, unsplittable rows and complete cell viewports must fit an available physical page. Set `FinalColumnSpacingAfter` to add space below the last occupied column after balancing. This space preserves the content's column breaks and stops at the physical page's bottom margin.

### Authoring model

`PdfDocumentScope` owns document settings and page boundaries. `PdfContentBuilder` is the single flow receiver used by document content, page content, components, logical groups, and row columns. This keeps reusable content independent of where it is placed.

Composition defaults come from `PdfCreateOptions.Theme`, an `OfficeTheme` that defaults to `OfficeTheme.Default`. Headings use the theme heading family, type scale, colour and spacing; tables without a style use the theme table style with a header rule, hairline rows, columns fitted to their content and right-aligned numbers; lists, panels and footer text follow the theme as well, and page numbers read `Page N of M`. Explicit default styles and block styles take precedence. `Title` and `Subtitle` sit above the heading hierarchy, and a title stays out of the generated outline:

```csharp
var document = PdfDocument.Create(new PdfCreateOptions { Theme = OfficeTheme.Modern, PageSetup = { Footer = { Show = true } } });
document.Content
    .Title("Community workshop handbook")
    .Subtitle("A practical reference for hosts and facilitators.")
    .H1("Before participants arrive")
    .Table(new[] { new[] { "Segment", "Minutes" }, new[] { "Welcome", "10" } });
```

Use `PdfTheme.FromOfficeTheme(theme)` with `ApplyTheme` to copy those styles into the options and adjust them.

For incremental authoring, use `var document = PdfDocument.Create(options)` and add blocks through `document.Content`. The same builder supports both ordinary statements and fluent chains; callbacks remain useful for grouping and page setup.

Image-file pages and image stamps accept at most 128 MiB of encoded data per image by default. Increase the limit for a trusted source when needed:

```csharp
using var images = new[] { "scan-1.png", "scan-2.png" }.ToPdf(
    new ImagePdfExportOptions { MaxEncodedImageBytes = 256L * 1024 * 1024 });

using var imageStream = System.IO.File.OpenRead("stamp.png");
using PdfDocument stamped = PdfDocument.Load("input.pdf");
stamped.Stamp.Image(
    imageStream,
    new PdfImageStampOptions { MaxEncodedImageBytes = 256L * 1024 * 1024 });
```

`PdfImageDocumentSource.FromFile(path, maxEncodedImageBytes)` applies the file-read budget when creating a source directly. If that source is passed to `sources.ToPdf(options)`, set `ImagePdfExportOptions.MaxEncodedImageBytes` to the intended limit too; document creation checks every source independently. For edits to existing PDF images, set `PdfImageEditOptions.MaxEncodedImageBytes` when adding, replacing, moving, or transforming a larger trusted image. Stamp streams are read from their current position. The byte budget applies before image decoding; decoded image and PDF output limits remain separate.

```csharp
PdfDocument.Create(document => document
    .Settings(options => {
        options.PageSetup.Size = OfficePageSizes.A4;
        options.PageSetup.Margins(OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)));
    })
    .Content(content => content
        .H1("Work items")
        .Row(row => row
            .FixedColumn(OfficeLength.Points(48), cell => cell.Paragraph("ID"))
            .AutoColumn(cell => cell.Paragraph("Owner"), maximum: OfficeLength.Points(100))
            .RelativeColumn(cell => cell.Paragraph("Description")))));
```

`Element(...)` is the uniform layout and semantics envelope. Its `Content(...)` callback receives the same `PdfContentBuilder`, so a reusable component or flow fragment does not need an element-specific API:

```csharp
PdfDocument.Create(document => document
    .Typography(OfficeRenderingProfile.Managed)
    .Settings(options => options.TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers)
    .Content(content => content.Element(element => element
        .Semantic(PdfSemanticRole.Article)
        .Background(OfficeColor.FromRgb(248, 250, 252))
        .Border(OfficeColor.FromRgb(148, 163, 184))
        .Padding(new OfficeInsets(OfficeLength.Points(12), OfficeLength.Points(10),
            OfficeLength.Points(12), OfficeLength.Points(10)))
        .MaxWidth(OfficeLength.Points(420))
        .Alignment(OfficeAlignment.Center)
        .KeepTogether()
        .Content(article => article
            .H1("Accessible report")
            .Paragraph("One composition path from API to tagged output.")
            .Row(row => row
                .FixedColumn(OfficeLength.Points(64), cell => cell.Paragraph("ID"))
                .RelativeColumn(cell => cell.Paragraph("Description")))))));
```

Decorated elements use a scoped flow frame rather than a second layout engine. Rows, sections, multi-column flow, layers, deferred content, nested elements, and explicit page breaks therefore retain their normal pagination behavior inside an element, while its background and borders continue across page fragments. `KeepTogether` and `KeepWithNext` are strict promises: content that depends on a dynamic page callback, automatic multi-column pagination, a deferred table, a generated table of contents, a canvas, or an explicit page boundary cannot be preflighted and is rejected when such a promise requires its complete height. Move that content outside the constrained element or flow instead of relying on best-effort pagination.

#### Rotate, scale or shrink an element

`Rotate` turns an element clockwise by any angle, `Scale` resizes it with its text, borders and links, and `ShrinkToFit` makes it smaller until it fits the space left on the page or in the column. Text in a rotated element runs as wide as on a full page; set `MaxWidth` to wrap it earlier:

```csharp
document.Content
    .Row(row => row
        .FixedColumn(OfficeLength.Points(24), side => side
            .Element(element => element.Rotate(270).Content(label => label.Paragraph("Quarter 1"))))
        .RelativeColumn(body => body.Table(quarterRows)))
    .Element(element => element.ShrinkToFit(minimumScale: 0.7).Content(content => content.Table(wideRows)));
```

A transformed element takes the space of its bounding box, stays whole and moves to the next page when it doesn't fit. When `ShrinkToFit` would have to go below `minimumScale` (0.5 by default), the element moves to the next page at the size that fits there. Content that is too large for a whole page, or at the minimum scale, throws an exception that says what to change. Tags, links and highlight annotations follow the element at any angle; PDF/A-1 links use the upright box around the turned text. Form fields can be scaled and turned by 90, 180 or 270 degrees; other angles are rejected because PDF fields can't show them. Free-text annotations can be scaled but not turned.

#### Show content once, skip it once or repeat it

`Flow` takes a `PdfFlowOptions`. `Occurrence` decides where its content appears when layout reaches it more than once:

```csharp
page.Header(header => header.Content(content => content
    .Flow(flow => flow.Paragraph("Letterhead"), new PdfFlowOptions { Occurrence = PdfFlowOccurrence.ShowOnce })
    .Flow(flow => flow.Paragraph("Annual report"), new PdfFlowOptions { Occurrence = PdfFlowOccurrence.SkipOnce })));

content.Element(element => element.Content(order => order
    .Flow(flow => flow.Paragraph("Order lines"), new PdfFlowOptions { Occurrence = PdfFlowOccurrence.Repeat })
    .Table(orderLines)));
```

`Repeat` works inside an element, row column, multi-column flow or a panel with `KeepTogether = false`: the content is painted again at the top of each page or column its container continues on. Tagged output reads it once and marks the copies as artifacts. Links in the copies stay clickable without a tag of their own, except in documents that declare PDF/UA, which requires one. Repeated content that leaves no room for the content after it throws an exception.

`MinimumRemainingHeight` starts a new page when less than that height is left. The check happens once, so a value larger than the page starts at most one new page.

#### Right-to-left layout

`PdfCreateOptions.ContentDirection` lays the whole document out from right to left. The first row or table column is on the right, multi-column text starts in the right column, list markers and indents are on the right, and `OfficeAlignment.Start` means right:

```csharp
var document = PdfDocument.Create(new PdfCreateOptions { ContentDirection = OfficeTextDirection.RightToLeft });
document.Content
    .Table(rows)
    .Element(element => element
        .ContentDirection(OfficeTextDirection.LeftToRight)
        .Content(content => content.Table(partNumbers)));
```

`Element(...).ContentDirection(...)` changes the direction of one part. Table styles, spans, widths and borders keep their logical column numbers and are mirrored with the columns, and tagged output keeps the authored order. `Left` and `Right` alignments stay physical. `PdfParagraph.BaseDirection` still sets the direction of a single paragraph's text.

Add `using OfficeIMO.Drawing;` when applying an `OfficeRenderingProfile`. `Managed` selects the shared dependency-light provider for its [horizontal static-font Arabic/Hebrew/Latin profile](officeimo.core-guide.md#managed-multilingual-shaping), including supported mark attachment and required Arabic ligatures. A declined run reports approximation loss, so `ThrowIfLoss()` rejects its fallback. Supply a profile containing your embedded font family, fallbacks, language and shaping provider when the document requires broader scripts or reproducible font selection.

For a complete generated sample, see [`Pdf.AuthoringModel.cs`](../Sources/OfficeIMO.Examples/Pdf/Pdf.AuthoringModel.cs). The existing report, invoice, label-sheet, ticket, table-style, drawing, dashboard, and statement examples build on the same public content model.

Rows make width intent explicit: `FixedColumn` uses points, `AutoColumn` measures content within optional bounds, `RelativeColumn` divides remaining space by weight, and `PercentColumn` consumes a percentage of the available row width. Use `Column(PdfColumnWidth, ...)` when the sizing value is created separately. Mixed rows reject a relative column when fixed, automatic, and percentage columns leave it no positive width. Automatic sizing measures panel text and padding as well as ordinary text and fixed-size primitives. Columns can contain the normal flow primitives, including rich text, lists, tables, images, drawings, form fields, annotations, and `Panel(...)` groups. Balanced automatic columns measure nested panels at their child widths and retain unfinished semantic and static flow groups with their following siblings. `PdfPanelStyle.LeftInset` and `RightInset` place the whole panel inside its containing frame, using `OfficeLength` values. The remaining width controls wrapping, maximum width and alignment on every page or column fragment. Negative insets extend the frame outward. Padding remains inside that frame. `PdfPanelStyle.RepeatFragmentDecoration` defaults to `true`: each page or column fragment repeats its vertical padding and top/bottom borders. Set it to `false` for a continuous panel whose top belongs to its first fragment and whose bottom belongs to its final fragment. Side borders and background continue across the fragments. Lists and table rows retain their legal breaks, including cell keep and widow rules within the padded content height.

`FragmentBottomInset` reserves space at the bottom of each fragment without moving the next fragment's first line. Closing padding can occupy that space; the default inset is zero. Flow images with `ScaleDownToFit` account for the panel's padding and inset when choosing their size. Continued images use the space available after the first fragment's top padding. Final content retains the full closing padding; intermediate fragments keep their normal capacity. Content that cannot leave closing space is rejected.

Use a side border's `PdfPanelBorder.Offset` to move its stroke independently of the content frame. Positive point values move it outward and negative values move it inward. Offsets preserve text wrapping and padding:

```csharp
using var document = PdfDocument.Create();
document.Content.Panel(panel => panel.Paragraph(p => p.AddText("Content in a continuous panel.")),
        new PdfPanelStyle {
            RepeatFragmentDecoration = false,
            Padding = new OfficeInsets(OfficeLength.Points(6), OfficeLength.Points(4), OfficeLength.Points(6), OfficeLength.Points(4)),
            LeftBorder = new PdfPanelBorder { Color = OfficeColor.Black, Offset = OfficeLength.Points(2) },
            RightBorder = new PdfPanelBorder { Color = OfficeColor.Black, Offset = OfficeLength.Points(2) }
        });
```
When columns start partway down a page, kept paragraphs, lists, panels and static flow groups can move past the partial columns to a full physical page. Headings and kept blocks retain their following siblings for final-page balancing. `BalanceKeptParagraphLines` allows a kept paragraph longer than a balanced column to span columns on one physical page. A kept paragraph that fits the chosen column stays whole. This option defaults to `false`; ordinary sequential frames retain their keep-together behavior. `HonorKeepWithNextWhenBalancing` defaults to `true` and keeps a breakable paragraph or list's final line group with the following block while balancing. Set it to `false` for source formats whose older layout modes ignore this rule in balanced columns. Partial physical pages and ordinary full-height frames retain their normal keep-with-next rules. Decorated elements, semantic groups, static components, and static flow with position capture or keep-together rules work inside rows. Page boundaries, sections, layers, automatic multi-column layouts, contextual or conditional flow, and nested rows remain outer layout boundaries.

Percentages are literal in every row. Use relative weights for proportional fill. `Panel` and `Element` preserve child blocks through the same container layout; `PanelParagraph` adds one ordinary paragraph inside that container. Keep-together content must fit a complete frame, including padding. Otherwise allow splitting.

### Shadows on panels, pictures, tables and shapes

`PdfPanelStyle`, `PdfImageStyle` and `PdfTableStyle` have a `Shadow`, and shapes keep theirs on `OfficeShape.Shadow`. All of them take the same `OfficeShadow`: a colour, an opacity, an offset, a blur and a spread, in points. A positive spread makes the shadow larger than the block, a negative one smaller, as in CSS. Only rectangles, rounded rectangles and ellipses without a clip can have a smaller shadow, and outlines without a fill a narrower one; other shapes, and pictures clipped to a path, ignore a negative spread.

```csharp
var shadow = new OfficeShadow(OfficeColor.FromRgb(15, 23, 42), opacity: 0.35, offsetX: 3, offsetY: 5, blurRadius: 10) {
    SpreadRadius = 1
};
using var document = PdfDocument.Create();
document.Content.Panel(panel => panel.Paragraph(p => p.AddText("Quarterly summary")), new PdfPanelStyle {
    Background = OfficeColor.White,
    CornerRadius = OfficeLength.Points(8),
    Shadow = shadow
});
document.Content.Table(new[] { new[] { "Region", "Total" }, new[] { "North", "1,204" } },
    new PdfTableOptions { Style = new PdfTableStyle { Shadow = shadow } });
```

The shadow follows rounded corners, picture clips and rotation. A table that continues on another page or column keeps its shadow on its real edges only; the edges at the break cast none. A panel closes its box on every page, so each part has a complete shadow. With `RepeatFragmentDecoration = false` a panel is cut like a table. A block without a background shows no shadow through its inside. Shadows take no space in the layout and move no page break, so leave room for them with `SpacingAfter`. Pictures inside a line of text or anchored in a table cell are drawn without one, and so are pictures added to a header or footer with `Image`. Pictures, tables and panels in a header or footer built with `Content` keep theirs.

Tagged output marks shadows as decoration. Blocks of the same size share one stored shadow image; each other size adds its own, usually a few kilobytes. PDF/A-1, and PDF/X-1a and PDF/X-3 with `FlattenRasterTransparencyForPdfX`, mix the shadow with `PdfXTransparencyBackground`, which is white unless you set it, not with what the page paints below it. Set it to the page colour on coloured pages. On the page such a shadow lies below all text and fills, so a filled block next to or around it covers it. Pictures and tables on a canvas keep their drawing order instead, so their shadow can cover what the canvas drew before. PDF/X-1a and PDF/X-3 without flattening refuse the save.

### Drawings, gradients and transparency

Drawing text preserves numeric font descriptors when the matching faces are registered in `PdfCreateOptions.RenderingProfile(...)`. Measurement and embedded PDF text use the same selected font program. Foreground text and inherited underline/strikethrough paint use `OfficeColor.A`; an explicit decoration color uses its own alpha. Foreground transparency preserves logical text, placement and run backgrounds. Fully transparent glyphs remain searchable in the PDF.

Drawing strokes support native linear and radial gradient shading through their shared outlines, including caps, joins, dashes, opacity, clipping, and affine transforms. Line and open-path end markers retain their stroke brush, opacity, transform and clip. Triangle, stealth, diamond and oval ends paint filled geometry; open-arrow ends paint an outline. Running headers and footers report `HeaderFooterPageBoundsClipped` when shape or marker paint extends beyond the physical page after applying the actual clip. `HeaderFooterPaintBoundsUnmeasured` records unassessed page clipping when contour inspection exceeds its work limit. Linear-light RGB gradients use calibrated PDF RGB shading, preserving the color field without adding sampled color stops. Explicit print-condition conversion uses the existing bounded CMYK sampling path with the gradient's interpolation mode. Alpha masks remain scalar opacity fields. Radial gradients with an explicit Repeat or Reflect mode use vector function-based shading, including fields with no finite cycle bound. Color and alpha retain the same periodic field, within the existing 1,024-stop PDF gradient bound. Explicit print-condition conversion uses the shared bounded ICC gradient sampler, with up to 4,096 CMYK samples and independent scalar alpha. Component functions retain the periodic geometry without rasterizing the PDF field.

The reader renders directly invoked function-based shadings at the requested image-export resolution. `ToDrawing()` samples these fields at one pixel per PDF point; use image-export or page-render options for a higher resolution. `PdfReadLimits.MaxFunctionShadingPixels` bounds aggregate intermediate pixels, and `MaxFunctionShadingEvaluationWork` bounds calculator work per page. Function-based shading patterns remain unsupported and produce a render diagnostic.

Gradient fills and strokes preserve color-stop alpha through native transparency masks, including header and footer shapes. Gradient direction follows the same local coordinates before and after an affine transform. Path and polygon fills preserve `OfficeShape.FillRule`, including even-odd holes, gradient clipping, affine transforms, and header and footer shapes.

Embedded SVG images and EMF, EMF+ and WMF pictures retain supported vector paths, gradients, clipping and text, also when they contain bitmaps. PDF tiling patterns store a reusable cell instead of a copy of every tile. Repeated link annotations share a generation-wide expansion budget derived from the patterns' existing `maximumTileCount` limits; nested patterns and running content consume the same budget. Paint that the SVG reader can import but the PDF vector writer cannot express uses raster fallback and reports `SvgImageRasterFallback`; incomplete SVG imports fail explicitly. Canvas gradients interpolate premultiplied channels, including linear-light RGB gradients. Imported SVG/XPS retains separate colour and alpha interpolation.

Drawing export retains bounded vector tiling patterns, isolated group opacity and blend modes, and alpha or explicit `PdfDeviceRgb` luminosity soft masks with transparent backdrops. Mask values remain separate from print color conversion. For colored luminosity masks, the PDF consumer chooses the DeviceRGB-to-gray conversion. The default sRGB luminosity standard and nontransparent mask backdrops reject export. Embedded drawing images preserve their interpolation setting. When reopening PDFs, the managed reader retains ordinary isolated Form groups with implicit or DeviceRGB blending space and no knockout. Invocation opacity applies once after overlapping paths, images, text, and nested forms are composed. Logical text extraction remains separate from that grouped paint. Non-isolated and knockout groups are composited with the backdrop they define in raster output; SVG output approximates them. Other group blending spaces remain outside this reader contract. The [Cairo group fixtures](../Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/Transparency/SOURCE.md) provide independent-producer coverage for overlapping child alpha and nested groups.

HTML and SVG adapters preserve positioned text without turning its line or advance measurements into an extra paint clip. Glyphs can extend beyond those layout boxes; authored CSS overflow and SVG clipping still constrain them. Explicit drawing text frames and public canvas text boxes retain their clipping behavior, including clipping link annotations to the visible frame.

`OfficeDrawing.AddVerticalText(...)` draws native positioned glyphs in PDF when the selected shaping provider supplies vertical advances and complete logical text coverage, the chosen font is embedded, and an `/ActualText` wrapper owns extraction. The writer preserves shaped glyph substitutions and X/Y offsets, marks the original text for extraction, and clips paint to the drawing text box. Without that font/provider contract it retains searchable stacked text and reports `vertical-text-stacked-fallback`; `PdfConversionReport.ThrowIfLoss()` rejects that approximation. The [vertical PDF reference gate](../Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Vertical/SOURCE.md) records the tested CJK scope and independent render/extraction checks.

### Text and fonts

These sections cover paragraph spacing, alignment, tabs, line breaking and the fonts PDF output embeds.

#### Paragraph font size and line spacing

`PdfCreateOptions.TextWhitespaceMode` controls ordinary spaces in flow text. `Collapse`, the default, keeps one separator between words and discards leading spaces. `Preserve` retains leading and repeated spaces within a line, counts each space during justification, and discards excess spacing at an automatic wrap. `Preformatted` retains literal spacing even when it creates additional blank lines. Tabs and explicit line breaks keep their separate behavior.

```csharp
var options = new PdfCreateOptions { TextWhitespaceMode = PdfTextWhitespaceMode.Preserve };
var document = PdfDocument.Create(options);
document.Content.Paragraph(p => p.AddText("  First   second"));
document.Save("preserved-spacing.pdf");
```

Paragraphs can use a fallback font size independently of the document default:

```csharp
var document = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = OfficeIMO.OfficeLength.Points(12) });
document.Content.Paragraph(p => p.AddText("First line\nSecond line"), style: new PdfParagraphStyle {
    FontSize = OfficeLength.Points(8),
    LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(14)),
    SpacingAfter = OfficeLength.Zero
});
document.Save("fixed-spacing.pdf");
```

`OfficeLineSpacing.Multiple(1.25)` sets the advance to 1.25 times each line's font size. `OfficeLineSpacing.Exact(OfficeLength.Points(14))` keeps a fourteen-point advance even when larger runs or inline elements extend beyond the line box. PDF requires positive multiples and exact heights.

Use `OfficeLineSpacing.AtLeast(OfficeLength.Points(20))` to let larger content expand a twenty-point line. The natural line height defaults to 1.4 times the font size. To change that factor, set `NaturalLineHeightMultiplier` on the paragraph, heading or list style. A zero minimum uses the natural height.

Font size and spacing are snapshotted with their style and apply consistently to paragraph measurement, pagination and rendering in flow, columns and nested frames.

Each wrapped line places its baseline using the fonts and sizes it contains. Larger text and lowered inline elements reserve their combined ascent and descent, including inside columns, table cells and canvas text boxes.

Wrapping paragraphs retain an identifier's delimiter-separated groups when the measured group fits the available line. An oversized group uses ordinary long-token splitting instead of a soft overflow allowance. Wrapping table cells use the same width admission, including paragraphs inside nested tables.

`PdfParagraph.AddLineBreak()` uses the paragraph run defaults. A larger font on a blank line can expand proportional or minimum spacing; exact spacing keeps its fixed advance.

#### Paragraph justification

`OfficeAlignment.Justify` uses `PdfParagraphStyle.JustificationMode` to select expandable boundaries. `Words`, the default, distributes extra width between word separators. `Characters` distributes it uniformly between shaped grapheme clusters, keeping combining sequences and shaped ligatures together. `JustifyExplicitLineBreaks` and `JustifyLastLine` independently select expansion for explicit-break and final lines; both default to `false`.

```csharp
var style = new PdfParagraphStyle {
    JustificationMode = PdfJustificationMode.Characters,
    JustifyExplicitLineBreaks = true,
    JustifyLastLine = true
};
var document = PdfDocument.Create();
document.Compose(layout => layout.Content(content => content
    .Paragraph(paragraph => {
        paragraph.AddText("Distributed first line");
        paragraph.AddLineBreak();
        paragraph.AddText("Final line");
    },
        OfficeAlignment.Justify, style: style)));
document.Save("distributed-text.pdf");
```

Paragraph fragments retain the source line policy across page, column and table-cell boundaries. Page-note paragraphs retain it across their supported continuation pages. A tab fixes its field anchor in both modes: earlier fields retain their advances, and only word separators after the last tab expand. Character distribution adds positive page-point spacing after layout; it does not compress ordinary spaces, admit additional words to a line or reproduce a native application's nonuniform character-expansion weights. Available fonts and the selected shaping provider still determine the original glyph metrics.

#### Paragraph tab stops

Explicit tab positions are finite point coordinates relative to the paragraph's continuation text frame. Zero is that frame's origin; negative positions can be reached from a hanging first line. A line consumes only stops ahead of its current cursor and skips earlier stops after a line break.

A hanging indent is a stop of its own, as in Word: with `IndentStart = 20` and `FirstLineIndent = -20`, the text after `1.` and a tab starts at 20 points, where the wrapped lines start. Add a stop before it, as below, to use a nearer position.

```csharp
var style = new PdfParagraphStyle { IndentStart = OfficeLength.Points(36), FirstLineIndent = OfficeLength.Points(-36) };
style.AddTabStop(OfficeLength.Points(-18));
PdfDocument.Create()
    .Compose(layout => layout.Content(content => content
        .Paragraph(paragraph => {
            paragraph.AddText("1.\tFirst field");
            paragraph.AddLineBreak();
            paragraph.AddText("Continuation\tLater field");
        }, style: style)))
    .Save("hanging-tabs.pdf");
```

The negative stop is eighteen points before the continuation text origin. Following lines retain that origin and their default tab interval. NaN and infinite positions are rejected.

Bar stops draw stationary vertical rules alongside the paragraph's lines:

```csharp
var style = new PdfParagraphStyle();
PdfTabStop rule = style.AddTabStop(OfficeLength.Points(72), PdfTabAlignment.Bar);
rule.BarWidth = OfficeLength.Points(0.5);
rule.BarColor = OfficeColor.Black;
```

Each rule spans its line's resolved height, including applied paragraph space before on the first line and space after on the last. Bars keep their paragraph origin through hanging indents, alignment and continuation. They leave glyph positions and positional tab selection unchanged. Paragraph and heading styles capture the rule's position, width and color; bar alignment is available on style declarations, while `PdfTextRun.Tab` accepts text alignments.

#### Decimal tab alignment

An explicit decimal tab can select its decimal separator independently of grouping punctuation:

```csharp
var style = new PdfParagraphStyle();
style.AddTabStop(OfficeLength.Points(180), PdfTabAlignment.DecimalSeparator).DecimalSeparator = '.';
using var pdf = PdfDocument.Create(new PdfCreateOptions { TextWhitespaceMode = PdfTextWhitespaceMode.Preserve });
pdf.Content.Paragraph(p => p.AddText("Total\t1,234.56"), style: style);
```

This aligns the period at 180 points from the paragraph frame. A value without the selected separator is right-aligned at that stop. Leaving `DecimalSeparator` unset retains the first-period-or-comma behavior. The setting survives paragraph-style copies and table layout.

#### Glyph width and character spacing

Run width and tracking adjust horizontal advances without changing font height:

```csharp
var condensed = PdfTextRun.Create("Condensed text", fontSize: OfficeLength.Points(12))
    .HorizontalTextScaling(75)
    .CharacterSpacing(OfficeLength.Points(0.5));

using var pdf = PdfDocument.Create();
pdf.Content.Paragraph(p => p.AddRuns(new[] { condensed, PdfTextRun.Create(" Natural text") }));
pdf.Save("run-spacing.pdf");
```

`HorizontalTextScaling` is a positive percentage; 100 retains the font's normal width. `CharacterSpacing` adds page points after each rendered glyph, independently of that percentage. Negative spacing condenses advances. The copy methods retain the source run's other formatting. Paragraph builders expose matching `HorizontalTextScaling(...)` and `CharacterSpacing(...)` controls; use 100 and zero to restore natural text for following runs. Measurement, wrapping and painting use these metrics in rich paragraphs, table cells, page text and positioned text.

#### Inline rules

Use `PdfInlineRule` for a horizontal band that fills the space remaining on a rich-text line:

```csharp
document.Content.Paragraph(paragraph => {
    paragraph.AddText("Signature: ");
    paragraph.AddInline(new PdfInlineRule(height: OfficeLength.Points(0.5), color: OfficeColor.Black,
        baselineOffset: OfficeLength.Points(-2)));
});
```

Height, `MaximumWidth` and `BaselineOffset` are in points. The baseline offset positions the bottom of the band relative to the text baseline; a negative value places it below that baseline. A null `MaximumWidth` fills the remaining line, while a positive value caps the width. Each layout resolves the width against its actual paragraph, table-cell or nested frame. The rule adds no intrinsic width during automatic table sizing, and text following a rule wraps normally if the rule consumes the rest of the line. A frame with no remaining width paints no band.

Rules can also be composed inside footnote separator callbacks. For example, `new PdfInlineRule(0.5, OfficeColor.Black, maximumWidth: 144)` draws a band up to two inches wide without extending beyond its line frame.

#### Hyphenation and inline visuals

```csharp
byte[] statusIcon = File.ReadAllBytes("status.png");
var hyphenation = new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(new[] {
    "auto-ma-tion",
    "ty-pog-ra-phy",
    "re-port-ing"
});

PdfDocument.Create(pdf => pdf.Content(content => content
        .Paragraph(paragraph => {
            paragraph.AddText("Automation status ");
            paragraph.AddInlineImage(statusIcon, OfficeLength.Points(12), OfficeLength.Points(12), altText: "Healthy");
            paragraph.AddText(" remains available during long reporting runs.");
        })),
    new PdfCreateOptions().UseTextHyphenationDictionary(hyphenation))
    .Save("inline-status.pdf");
```

Inline elements participate in normal line wrapping. In tagged output, image and box alternative text is carried into the structure tree.

Lines wrap at Unicode line-break opportunities (UAX #14), including after hyphens and slashes and between CJK characters. For pattern-based hyphenation without a word list, use `new PdfCreateOptions().AutomaticHyphenation("en-US")`. The embedded patterns cover US English (`en-US`) and reformed German (`de-DE`); other languages are not hyphenated. Automatic hyphenation and `UseTextHyphenationDictionary` share one hyphenation hook, so the last one configured applies.

#### Fonts and embedding

Text set in a standard font slot (`Helvetica`, `Times` or `Courier`) uses an installed font from the default theme's fallback lists and embeds it as a subset: the body font chain (Aptos, Calibri, Carlito, Helvetica Neue, Arial, Liberation Sans) for `Helvetica`, Times-compatible faces (Times New Roman, Liberation Serif, Tinos) for `Times` and the monospace chain (Consolas, Menlo, Courier New, Liberation Mono) for `Courier`. Office converters back a slot they leave unregistered with a metric-compatible face first (Arial, Liberation Sans; Courier New, Liberation Mono), because such a slot stands for a source family like Arial. A family with real bold and italic faces is preferred, so emphasis survives the fallback. When a registered family lacks a bold face, PDF text adds weight to the selected outline; a missing italic face uses a slanted outline. Supplied physical faces take precedence. Fonts you register yourself (`FontFamily`, `RegisterFontFamily`, `OfficeFontFamily`) are never replaced, and sections that use the same face share one subset.

When the default font lacks a character, such as 山 or ✓ in Aptos, only that character comes from another installed font, chosen from the groups in `PdfCreateOptions.TextFallbacks`, and the rest of the document keeps its font. The added font is embedded as a subset too. A character that no installed font has still stops the output with an exception that names it. A font you chose yourself gets no automatic help: call `TextFallbacks()` to allow it. Set `TextFallbacks` to `None`, or a `ResourcePolicy` without installed fonts, to refuse other fonts.

Set `PdfCreateOptions.EmbedDefaultFonts = false` to write the non-embedded standard PDF fonts instead. When no font file from the fallback list is installed, the document still saves with the standard font and reports a `font-not-embedded` warning without loss, because only the appearance depends on the viewer. Slots reserved by a text fallback set stay free for the fallback fonts. Office converters follow their `ResourcePolicy`: when installed fonts are not allowed, they write the standard fonts.

Each embedded font follows the licence in its OS/2 `fsType` field. When a font sets more than one of Restricted License, Preview & Print and Editable, the least restrictive permission applies, so a Restricted font that also allows Preview & Print is embedded. A font that allows no embedding, or only bitmap embedding, is never embedded: writing a document that uses it as a registered font family throws `NotSupportedException` with the reason, and an installed fallback face like that is skipped for the next candidate. A font that forbids subsetting is embedded whole and without a subset tag. A font with no OS/2 table declares no restriction. PDF/A conversion applies the same rule to supplied and installed substitutes and reports a refused one as `FontNotEmbeddable`.

#### Symbol, Wingdings and Webdings

Office documents store text in these fonts as character codes: a check mark in Wingdings is the letter `ü`, or the private-use character U+F0FC. A run with `FontFamily = "Wingdings"` accepts both. With the font registered, the PDF paints its glyph and copies and searches as `✔`. Without it, the run is written as `✔` when an available font has the character. If none does, ordinary codes stay as they were typed, and private-use codes still become the character, which has no glyph to draw. Text in Wingdings 2 and Wingdings 3 is painted when the font is available and keeps the codes as its text.

Reading a PDF gives the same characters for text in Symbol, ZapfDingbats, Wingdings and Webdings when the file doesn't map it to Unicode itself.

#### Embedded-font Latin ligatures

Generated PDFs use `PdfTextShapingMode.OpenTypeLigatures` by default for embedded TrueType and OpenType/CFF fonts. Measurement and painting use the same glyph run; Unicode mappings retain the source text for extraction, search, and redaction.

Set `PdfCreateOptions.TextShapingMode = PdfTextShapingMode.UnicodeScalar` to retain separate scalar glyphs and the previous wrapping behavior. Per-run feature settings such as `OfficeTextFeatureSettings.Default.With("liga", 0)` disable that optional feature; the language system's required feature remains enabled. `LatinLigatures` remains available for the presentation-character substitutions supported by that mode.

Right-to-left text is painted in visual order, with a separate text-show operation for each direction and a ToUnicode mapping that names the letters, so PDF readers put copied and extracted Arabic and Hebrew words in reading order themselves. `ActualText` stays where the glyphs don't tell the text:

- on a letter painted together with its combining marks;
- on positioned lines whose painted order fits more than one text, such as a number after a Hebrew word in a left-to-right line.

In tagged files, positioned right-to-left text keeps its reading order as `ActualText` of its structure element. Poppler and PDFium turn the letters of a right-to-left `ActualText` around, so they return a marked letter after its marks. Poppler, MuPDF and pdf.js also don't mirror brackets in right-to-left text.

Without tags, a line of right-to-left words and punctuation is painted from its left end, which is how pdf.js finds the spaces between words. MuPDF then moves a full stop that ends the first line of a block to its start. Lines with numbers or left-to-right words, and every line of a tagged file, are painted in reading order, where pdf.js can leave out spaces.

Pair kerning is on by default for embedded fonts (OpenType GPOS or `kern` pairs) and for the standard Helvetica and Times fonts (Adobe AFM pairs). Set `PdfCreateOptions.TextKerning = false` for nominal advances; runs with explicit feature settings keep their own `kern` value.

For multilingual font shaping, `PdfCreateOptions.TextShapingProvider` accepts the shared `OfficeManagedTextShapingProvider.Instance` as well as an optional provider. The managed horizontal static TrueType/CFF profile applies selected Arabic joining forms and required ligatures, Latin/Hebrew/Arabic mark-to-base, mark-to-ligature and mark-to-mark attachment, contextual substitutions and supported pair adjustments. The automatic directional and marked-Latin routes use the same Core owner. Font-selected script and language features determine support; merely loading a font program does not qualify all of its layout operations.

When default managed OpenType shaping accepts a complete run, `PdfDocument.AnalyzeTextEncoding()` and PDF writing use its glyph coverage. A decomposed accent can use a covered precomposed glyph even when the font lacks the separate combining glyph; extraction retains the original Unicode text. `UnicodeScalar` checks the original scalars and requires their glyphs.

Canonical font-aware normalization retains each complete original Unicode source cluster once. Arabic mark ordering preserves joining controls and CGJ boundaries; retained nonpainting controls have zero advance and verified blank outlines. Native-compatible composition can use a covered composite across a lower-class intervening mark, which differs from UAX #53's adjacent-only recomposition guidance. Supported positioning can legitimately leave a zero-advance mark at its nominal font position when the font supplies no applicable parent anchor; no anchor is invented.

Emoji ZWJ, keycap, skin-tone, flag and tag sequences shape to the font's own ligature with the complete sequence kept for extraction. Variation selectors pick a glyph through the font's variation-sequence map and are skipped when matching ligatures; leftover joiners and selectors are written as zero-advance blank glyphs. Color glyphs are painted as described in [Embedded fonts and color emoji](#embedded-fonts-and-color-emoji). Fonts whose only glyphs are CBDT/CBLC pictures, such as the CBDT releases of Noto Color Emoji, load too; fonts with only sbix or EBDT/EBLC bitmaps still need outline tables.

The static multilingual profile also shapes the nine main Indic scripts, Sinhala, Thai, Lao, Khmer and Burmese with TrueType fonts that have OpenType layout tables. Thai, Lao, Khmer and Burmese text breaks between dictionary words. With `TextFallbacks()`, a document picks an installed font for each of these scripts from the text it contains, for example Leelawadee UI, Nirmala UI and Myanmar Text on Windows, or Khmer Sangam MN and Sinhala Sangam MN on macOS. A keycap or another enclosing mark that a TrueType font doesn't anchor is centered on its character. OpenType/CFF fonts need a full provider for these scripts.

The profile declines variable anchors, feature variations, other scripts that need syllable shaping such as Tai Tham and Javanese, and true vertical glyph layout. Hinting adjustments on anchors are ignored, since PDF glyphs are placed in font units. Keep a full OpenType provider such as the optional `OfficeIMO.Drawing.HarfBuzz` adapter when those operations are needed. These limits are separate from the font loader's broader TrueType, CFF/CFF2 and variation support. Inspect conversion diagnostics and use a strict no-loss policy when approximated fallback is unacceptable.

See the [PDF font support contract](../Docs/officeimo.pdf.current-state.md#resources-fonts-and-trust) for supported substitutions and limits, and the [shared managed shaping contract](officeimo.core-guide.md#managed-multilingual-shaping) for source-cluster and provider behavior.

Feature settings also turn on what a font offers beyond the defaults, for one piece of text at a time. The built-in shaping and the HarfBuzz adapter both apply them, and copied or searched text keeps the original characters:

```csharp
paragraph.AddText("Small Caps").FeatureSettings(OfficeTextFeatureSettings.Default.With("smcp", 1));      // small capitals
paragraph.AddText("1,204.50").FeatureSettings(OfficeTextFeatureSettings.Default.With("tnum", 1));        // figures of equal width
paragraph.AddText("1987").FeatureSettings(OfficeTextFeatureSettings.Default.With("onum", 1));            // old-style figures
paragraph.AddText("office AVATAR").FeatureSettings(OfficeTextFeatureSettings.Default.With("liga", 0).With("kern", 0));
```

A font without a requested feature draws the text without it, and the conversion report names the feature and the font in a `missing-font-feature` warning, without loss. The standard PDF fonts have no features.

`PdfParagraph.RunDefaults.FeatureSettings` applies the same per-run policy to subsequent plain, styled, linked and fallback text. Assign `OfficeTextFeatureSettings.Default` to restore the default policy. Runs supplied through `AddRuns(...)` retain their own feature settings.

```csharp
PdfDocument.Create(pdf => pdf.Content(content => content
    .Paragraph(paragraph => {
        paragraph.RunDefaults.FontFamily = "Report Serif";
        paragraph.RunDefaults.StandardFont = null;
        paragraph.RunDefaults.FeatureSettings = OfficeTextFeatureSettings.Default.With("kern", 1);
        paragraph.AddText("AV");
        paragraph.RunDefaults.FeatureSettings = global::OfficeIMO.Drawing.OfficeTextFeatureSettings.Default;
        paragraph.AddText(" Default text.");
    })), options)
    .Save("text-features.pdf");
```

Register the named family in `options` before using it. Feature support depends on the selected font and shaping provider. Prepared rich header and footer runs retain their settings through glyph placement, alignment and decoration widths.

#### Supply document font families

Applications can supply a font family independently of the host's installed fonts. Provide every face needed by the document, then register any source-family replacement explicitly:

```csharp
using OfficeIMO.Pdf;

var fonts = new PdfCreateOptions().RegisterNamedFontFamily(
    PdfEmbeddedFontFamily.FromFiles("Carlito",
        "Fonts/Carlito-Regular.ttf",
        "Fonts/Carlito-Bold.ttf",
        "Fonts/Carlito-Italic.ttf",
        "Fonts/Carlito-BoldItalic.ttf"));

fonts.RegisterFontFamilySubstitution("Calibri", "Carlito",
    PdfFontFamilySubstitutionImpact.LayoutSensitive);
```

Pass `fonts` through `WordPdfExportOptions.PdfOptions` or `RtfPdfExportOptions.PdfOptions`. Registration makes a family available; a substitution selects it for the named source family. Supply the same files and mappings on each host to make that selection independent of system-font discovery. Other document families still need their own registrations or the normal fallback policy.

These files are supplied by the application and are not bundled with the PDF package. Use fonts whose licensing permits the intended embedding and distribution. `LayoutSensitive` records that replacement can affect layout. `Compatible` expresses the caller's compatibility intent; registration does not verify identical glyph advances, line metrics or pagination for the source and replacement font versions. Inspect the conversion report and representative output when choosing a substitute.

#### Literal text to PDF

`OfficeConverter` converts literal TXT content to PDF without interpreting Markdown or HTML:

```csharp
using OfficeIMO.Pdf;

using OfficeIMO;

using var source = File.OpenRead("report.txt");
using var destination = File.Create("report.pdf");
OfficeConversionReport report = OfficeConverter.Convert(source, OfficeDocumentFormat.Text,
    destination, OfficeDocumentFormat.Pdf,
    new OfficeConversionOptions {
        PlainTextPdf = new PdfTextImportOptions { TabSize = 4 },
        MaxInputBytes = 64L * 1024 * 1024
    });
```

The converter detects UTF-8, UTF-16 and UTF-32 byte order marks and otherwise decodes strict UTF-8. `EncodingName` selects an explicit encoding available in the host; a conflicting BOM or invalid byte sequence fails conversion. Seekable input position is restored and the caller's stream remains open.

Lines, blank lines and repeated spaces are preserved. Tabs advance to source-column stops, form feeds start pages, long lines wrap, and empty input produces one blank page. Defaults are ten-point Courier, 16 million decoded/expanded characters and 10,000 generated pages. `PdfTextImportOptions.PdfOptions` controls fonts and page geometry. Supply embedded font bytes for characters outside the selected font's coverage; unsupported glyphs fail output rather than publishing replacement text.

### Tables

Tables use the same flow builder as paragraphs; these options change how a single cell or the whole table is placed.

#### Fit text within one table cell

Use `PdfTableCell.WithShrinkTextToFit()` to reduce a cell's text size within its available width without reducing its neighbors. Combine it with `WithNoWrap()` to keep each source line together. `PdfTableStyle.MinimumShrinkFontSize` sets the font-size floor, with six points as the default. `PdfTableStyle.ShrinkTextToFit` retains its separate behavior of fitting the whole row.

```csharp
var account = PdfTableCell.TextCell("A long account identifier")
    .WithNoWrap()
    .WithShrinkTextToFit();
```

#### Page subtotals and brought-forward amounts

Long invoices and reports often need values that depend on where the table breaks. Declare column aggregates on `PdfTableStyle.PageSummary` and place their tokens in summary rows: page footer rows close every page that continues, continuation header rows open every following page after the repeated headers, and the table's own footer rows close the last page.

<!-- powerforge:code source="Build/DocumentationExamples/Pdf/Program.cs" region="PageSubtotals" -->
```csharp
var invoiceStyle = PdfTableStyles.Minimal();
invoiceStyle.FooterRowCount = 1;
var pageSummary = invoiceStyle.PageSummary = new PdfTablePageSummary();
PdfTableAggregate amount = pageSummary.Sum("amount", column: 2, format: "N2");
pageSummary.AddContinuationHeaderRow("Brought forward", "", amount.BroughtForwardToken);
pageSummary.AddPageFooterRow("Carried forward", "", amount.RunningToken);

var invoiceLines = new List<string[]> { new[] { "Item", "Description", "Amount" } };
for (int line = 1; line <= 120; line++) invoiceLines.Add(new[] { line.ToString(), "Consulting hour", "125.00" });
invoiceLines.Add(new[] { "Total", "", amount.RunningToken });

PdfDocument.Create(pdf => pdf.Content(content => content.Table(invoiceLines, new PdfTableOptions { Style = invoiceStyle })))
    .Save("Invoice-lines.pdf");
```
<!-- /powerforge:code -->

Each aggregate offers three tokens. `PageToken` covers the rows on the current page, `BroughtForwardToken` the rows on earlier pages, and `RunningToken` every row up to the end of the current page, which is the carried-forward amount at a page break and the grand total on the last page. Continuation header rows are laid out before their page's rows are known, so they accept only brought-forward tokens. `Sum`, `Count`, `Minimum` and `Maximum` are available through `PdfTableAggregate`. Values are parsed from the column's body cell text with `FormatProvider`, or supplied by `ValueSelector`, and formatted with `Format`; both default to the invariant culture so output does not depend on the machine.

Values describe the rows that actually landed on each page. A body row counts on the page where it starts, including a row that continues onto the next page. Summary rows are measured with the values they will show before a row is placed, so adding them never shifts a row onto a page whose totals were already drawn. Summary rows use the table's footer styling and the table's column widths.

Set `PdfTableStyle.RepeatFooterRows = true` to close every page fragment with the table's own footer rows, with or without aggregates. A page whose single unsplittable row leaves no room for the page footer omits that footer; the next page's brought-forward amount still includes the row. Page summaries apply to eager flow tables and are rejected for deferred and positioned tables, tables in row columns, tables with block content in cells and tables with footnote references.

#### Clipped table-cell fragments

Use `PdfTableCell.WithViewport` when a cell is represented by a fragment of a larger cell. The viewport describes the full box, the visible fragment and its offset in one coordinate system. Text wraps and aligns in the full box; the renderer clips it to the fragment. Diagonal borders use the full box too, while ordinary edge borders follow the fragment's configured border style.

```csharp
var lowerHalf = PdfTableCell.TextCell("Bottom aligned")
    .WithViewport(new PdfTableCellViewport(
        contentWidth: OfficeLength.Points(100), contentHeight: OfficeLength.Points(48),
        width: OfficeLength.Points(100), height: OfficeLength.Points(24), offsetY: OfficeLength.Points(24)));

var fragmentStyle = PdfTableStyles.Minimal();
fragmentStyle.HeaderRowCount = 0;
fragmentStyle.ColumnWidths = new OfficeLength?[] { OfficeLength.Points(100) };
fragmentStyle.FixedRowHeights = new OfficeLength?[] { OfficeLength.Points(24) };
fragmentStyle.VerticalAlignments = new List<OfficeTextVerticalAlignment> { OfficeTextVerticalAlignment.Bottom };

PdfDocument.Create().Compose(document => document.Page(page =>
    page.Content(content => content.Item(item =>
        item.Table(new[] { new[] { lowerHalf } }, options: new PdfTableOptions { Style = fragmentStyle })))))
    .Save("cell-fragment.pdf");
```

The viewport scales with the rendered cell dimensions and preserves cell links and named destinations. Images, data bars and icons retain their full-cell geometry too and clip to each visible fragment. Rotated and cropped images remain visible when their drawn content crosses the fragment, and their links stay inside it. It works in normal flow, column flow and canvas tables. A viewport's complete visible row span must fit on one page; split larger cells into explicit fragments before rendering. A cell with check boxes or form fields rejects a viewport; place interactive fields separately. Pass `null` to `WithViewport` to return a copy with ordinary cell layout. `PdfCellIcon.HorizontalAlignment` can position an icon independently of the cell text.

#### Floating tables

Set `PdfTableStyle.HorizontalOffset` to translate a table after alignment or floating placement. The value is measured in points: positive values move right and negative values move left. Translation preserves the available table width, column widths and vertical flow, including page continuations and tables inside rows or section columns.

Set `PdfTableStyle.Position` to a `PdfTablePosition` to place a table relative to the current text flow, page margins, or page edges. Offsets and text clearances are measured in points; positive vertical offsets move down the page. Paragraphs wrap beside the table and regain their full width below it. Wide inline objects move below the table when the side interval is too narrow. Headings, lists, images, and other structured blocks use space below intersecting floating tables.

Floating placement ignores the table's flow spacing (`SpacingBefore` and `SpacingAfter`). Deferred tables apply their top anchor once across all batches. Vertical `Inside` alignment uses the top edge on odd output pages and the bottom edge on even pages; `Outside` reverses those edges. Center, bottom, inside, and outside alignment require an eager table because a deferred table's total height is not known before its rows are streamed. Floating placement is supported in document flow; tables inside row columns reject `Position`, and Word multi-column sections retain an approximation diagnostic.

### Logical text for positioned canvas paint

Use `ActualText` to give positioned paint one logical string. When adjacent spans need reliable extraction spacing, provide their extraction rectangles in top-left page coordinates:

```csharp
byte[] logicalText = PdfDocument.Create(pdf => pdf.Content(content => content
    .Canvas(canvas => canvas.ActualText("Total: 42", OfficeLength.Points(10), OfficeLength.Points(28), OfficeLength.Points(80), OfficeLength.Points(12),
        paint => paint.Text("Total: 42", OfficeLength.Points(10), OfficeLength.Points(28), OfficeLength.Points(80), OfficeLength.Points(12)))))).ToBytes();
```

The rectangle describes logical text geometry; it does not resize the paint. Paint and replacement text share an owner, so editing the replacement alone is rejected when it cannot safely preserve the painted content. The existing overloads without a rectangle remain available for grouped paint and point anchors.

Associate a recoverable source with an individual structure element using `PdfCanvasStructureOptions.AddAssociatedFile`. For a MathML supplement, provide `application/mathml+xml` and the `Supplement` relationship:

```csharp
var formulaStructure = new PdfCanvasStructureOptions { AltText = "x squared" }
    .AddAssociatedFile(new PdfEmbeddedFile("x-squared.mathml",
        System.Text.Encoding.UTF8.GetBytes(
            "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><msup><mi>x</mi><mn>2</mn></msup></math>"),
        "application/mathml+xml", PdfAssociatedFileRelationship.Supplement));

byte[] mathematicalPdf = PdfDocument.Create(pdf => pdf.Content(content => content
    .Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Formula,
        expression => expression.ActualText("x^(2)",
            paint => paint.Text("x2", OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(60), OfficeLength.Points(20))), formulaStructure))),
    new PdfCreateOptions().EnableTaggedPdfCatalogMarkers()).ToBytes();
```

These files are attached to the structure element's `/AF` entry and are also discoverable through `PdfDocument.Attachments`. They are not document-level associations. Plain output selects PDF 2.0 when a structure association is emitted; PDF/A-3 groundwork retains its PDF 1.7 version. Tagging must be enabled. File names are unique across catalog and structure attachments; identical structure files share a payload, while conflicting descriptions or bytes fail generation. Supply `ModificationDate` when archival policy requires it. Undated PDF 2.0 associated files omit the optional stream-parameter dictionary; catalog associations in PDF 2.0 also require a MIME type. Explicit profile checks include structure-file dates and the selected output version. This API does not request or prove a compliance profile.

### Output size and images

Page content is Flate-compressed by default, including direct `PdfDocument.Create` authoring. `PdfCreateOptions.CompressContentStreams = false` keeps page operators plain. ICC profiles, embedded files and widget appearances are compressed independently; XMP packets remain uncompressed. Identical graphics states, shadings, functions and untagged Form resources are shared within the document. Byte-identical page programs also share storage while retaining each page occurrence. Direct authoring writes PDF 1.4 with a classic cross-reference table unless you choose a version or a compliance profile; compact object and cross-reference streams are available through `Optimization`. HTML conversion writes PDF 1.7 with object and cross-reference streams by default; see [HTML to PDF](../Sources/OfficeIMO.Html.Pdf/PDF.md#pdf-version-and-file-size).

Supported PNG/JPEG ICC profiles are retained as ICCBased image resources. Pictures that are normalized to PNG, such as TIFF, WebP and CMYK JPEG, are converted from their profile to sRGB. A profile that cannot be used is left out and reported as approximated content. Indexed PNGs keep their palette and transparency mask. Supported SVG input to `AddImage(...)` and `TryPrepareImageBytes(...)` is rendered through the shared managed drawing engine and normalized to PNG within the image transcode pixel limit. Unsupported SVG features are rejected rather than silently omitted.

EXIF rotation and mirroring use placement matrices, and layout uses the oriented dimensions. JPEG DCT payloads, PNG sample depth, profiles, transparency masks and repeated-image sharing survive orientation changes. Sixteen-bit PNG and TIFF and ten- and twelve-bit AVIF colour and alpha samples are retained with PDF 1.5+ output, for example `FileVersion = PdfFileVersion.Pdf17`; the default PDF 1.4 rounds them to eight bits. Choose the version before adding pictures: they are prepared for the version set at that moment, and a later change to PDF 1.5+ does not bring TIFF and AVIF depth back. TIFF files with an ICC profile are reduced to eight bits when they are converted from HTML or a document model, and `AddImage(...)` does not accept them. The save report lists each picture on a page that loses depth as `content-approximated` information, whether the PDF version, downsampling, print colour conversion or a decoder without deep samples (HEIC, JPEG 2000, JPEG XR, high-precision JPEG) reduced it. That entry does not count as loss, so a save with the default settings succeeds. Visible signature images use the same image-resource allocator and target-version rules. Managed display and PDF-to-drawing replay apply the PDF placement exactly once; image extraction retains the original JPEG bytes.

Attach a `PdfConversionReport` through `ReportDiagnosticsTo(...)` to inspect authored overflow and clipping in rows, fixed boxes, paragraph frames, rotated and viewport cells, free-text annotations, and running content. Paint checks include glyph ink, decorations and inline elements. Standard-font checks use Adobe glyph bounds; embedded-font checks use the selected outlines. Reports distinguish preserved overflow from clipped paint. Bounded inspection reports unassessed geometry when its limits are exceeded or nominal standard-font bounds cannot prove loss through a partial path clip. These checks do not change layout or text emission.

PNG embedding keeps scanned-page images compact without changing their pixels. See the [image capability matrix](../Docs/officeimo.image-export-capability-matrix.md) for supported sample depths and transparency behavior.

### Attachment authoring limits

Catalog authoring accepts up to 128 MiB per file through `PdfCreateOptions.MaxEmbeddedFileBytes` and 256 MiB across the catalog through `MaxTotalEmbeddedFileBytes` by default. `AddEmbeddedFile` checks these limits before copying payload bytes into the collection. A rejected add or limit reduction throws `InvalidDataException` and leaves existing files and settings unchanged. `ClearEmbeddedFiles()` restores the collection's available capacity.

Structure attachments have the same defaults through `PdfCanvasStructureOptions.MaxAssociatedFileBytes` and `MaxTotalAssociatedFileBytes`. Each structure collection enforces its own admission limits. At save, the document options also apply to every emitted attachment and to their combined payload total. Catalog files count once each; identical structure associations that share one emitted file specification count once across pages. Different files count separately even when their bytes match.

Set explicit larger limits before adding trusted larger inputs. For example, these settings accept a file up to 256 MiB and a collection up to 512 MiB:

```csharp
var attachmentOptions = new PdfCreateOptions {
    MaxEmbeddedFileBytes = 256L * 1024 * 1024,
    MaxTotalEmbeddedFileBytes = 512L * 1024 * 1024
};

var structureOptions = new PdfCanvasStructureOptions {
    MaxAssociatedFileBytes = 256L * 1024 * 1024,
    MaxTotalAssociatedFileBytes = 512L * 1024 * 1024
};
```

All four limits must be positive. Standalone `PdfEmbeddedFile` descriptions keep their existing construction behavior; collection admission applies the selected limits. A combined-limit failure occurs before output bytes are written, so it preserves an existing destination file or stream. These limits bound admitted and emitted payload bytes, not defensive snapshot multiplicity or peak process memory. Use `MaxGeneratedOutputBytes` separately to bound the serialized PDF. Attachment reading and editing use `PdfLoadOptions.Limits.MaxTotalAttachmentBytes` as described below.

## Read and inspect

<!-- powerforge:code source="Build/DocumentationExamples/Pdf/Program.cs" region="Read" -->
```csharp
PdfDocumentReadResult result = PdfDocument.Load("Service-review.pdf").Read();
foreach (PdfLogicalPage page in result.Pages) {
    Console.WriteLine($"Page {page.PageNumber}: {page.Paragraphs.Count} paragraphs, {page.Tables.Count} tables");
}
Console.WriteLine(result.ExtractMarkdown());
```
<!-- /powerforge:code -->

`PdfDocument.Load` accepts a path, stream or bytes and parses the file once; reuse the same `PdfDocument` for `Read`, `Inspect`, `Analyze`, compliance checks and page operations. Seekable input streams are read from the beginning and restored to their original position; non-seekable streams are read forward. Input that is not a PDF, or is too damaged to recover any page, fails at `Load` with `OfficeInvalidFileException`. A missing or wrong password or recipient certificate fails there with `OfficePasswordException`, and a file over a read limit with `OfficeLimitExceededException`. Damage the lenient reader can repair still opens: `RepairReport` lists what was repaired, and the same findings are the diagnostics of the `PdfLoadOptions.OnReport` report.

`Save()` writes back to the path the document was loaded from. A document loaded from a writable, seekable stream replaces that stream's contents and leaves it open, as Word, Excel and PowerPoint do. A read-only or forward-only stream, and a stream read in place with `PdfInputMode.Seekable`, is only read; save that document to a path or another stream.

### Load once and build one semantic read result

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("statement.pdf");
PdfDocumentReadResult result = pdf.Read(); // Structured is the default profile.

foreach (PdfLogicalPage page in result.Pages) {
    foreach (PdfLogicalParagraph paragraph in page.Paragraphs) {
        Console.WriteLine(paragraph.Text);
    }

    foreach (PdfLogicalTable table in page.Tables) {
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);
        Console.WriteLine($"Page {page.PageNumber}: {data.Rows.Count} table rows");
    }
}

string markdown = result.ExtractMarkdown();
PdfDocumentProperties properties = result.Properties;
PdfDocumentInfo info = pdf.Inspect();
IReadOnlyList<PdfBookmarkItem> bookmarks = info.Bookmarks;
IReadOnlyList<PdfLogicalLinkAnnotation> links = result.Links;
IReadOnlyList<PdfFormField> formFields = info.FormFields;
bool hasAttachments = info.HasEmbeddedFiles;

IReadOnlyList<PdfExtractedImage> images = pdf.Images.Extract();
IReadOnlyList<PdfImagePlacement> placements = pdf.Images.GetPlacements(OfficePageSelector.FromRange(1, 2));
IReadOnlyList<PdfExtractedAttachment> attachments = pdf.Attachments.Extract();
```

For inspection workflows, `pdf.ReadForInspection()` retains readable pages when a selected page has unmappable text or an unsupported content-stream filter:

```csharp
PdfInspectionReadResult inspection = pdf.ReadForInspection();
foreach (PdfPageReadOutcome outcome in inspection.PageOutcomes) {
    Console.WriteLine($"Page {outcome.PageNumber}: {outcome.Status}");
}
string readableText = inspection.Document.Text;
PdfDocumentInfo sourceStructure = inspection.SourceInfo;
PdfRepairReport repairs = inspection.RepairReport;
```

Outcomes preserve caller order and repeated page selections. Failed pages have no logical page; their geometry, links, annotations and document metadata remain in `SourceInfo`. `CompletedAllSelectedPages` describes page completion only. Authentication, permission, parser, resource-limit, cancellation and unexpected stage failures still stop the operation. Ordinary `Read()` keeps its existing fail-fast behavior. Lenient parsing reports recoveries and detected-only issues separately; `PdfLoadOptions.ParsingMode = PdfParsingMode.Strict` rejects structural defects.

For native text and metadata without image assets or secondary form-widget objects, use `ReadForInspection(new PdfLoadOptions { IncludeImages = false, IncludeFormWidgets = false })`. The same options apply to ordinary `Read()`. `IncludesImages` and `IncludesFormWidgets` on the logical result record the requested projections. Native text inside Form XObjects is retained. Source field facts and values remain subject to the canonical parser's form budgets; these flags omit later image and widget construction. Excluding images also omits the optional visual primitive scan, which can materialize Type3 glyph images; `page.HasVisualPrimitiveCounts` reports whether its counts are available.

Each logical page also retains `IncludesImages` and `IncludesFormWidgets`, including after page selection. An empty unrequested collection does not establish source absence. `AnalyzeExtractionScope()` and logical PDF conversions that report content loss require these projections and visual counts; they throw `InvalidOperationException` for a reduced read. Text and table extraction remain available. Use the default full read when you need omission analysis or conversion diagnostics.

Each `page.Analysis.DecodedRuns` item exposes `DecodingEvidence`. It distinguishes ToUnicode, predefined Adobe maps, font encodings, Windows-1252 fallback and ActualText replacement. `FontProgram` marks composite text read from the embedded font program when `ToUnicode` and the character collection did not supply it. A run reports one source: when `ToUnicode` maps some of its codes, the run reports `ToUnicode` even if the character collection or font program recovered the others, and a run that mixes the collection with the font program reports `FontProgram`. A simple font's `ToUnicode` map that leaves codes out is completed from the font's `Differences` or declared encoding. `UnmappedCodeBytes` counts raw character fallback inside a ToUnicode run; `UsedFallback` describes the returned logical text. ActualText retains the underlying mapping source without claiming that its replacement matches the painted glyphs. A public `PdfUnsupportedTextMappingException` exposes the font resource, base font, encoding and declared-ToUnicode state when extraction cannot map shown codes. These facts describe decoding, not text accuracy, author identity or visual fidelity.

`PdfLoadOptions.PreferToUnicode` selects the Unicode-map path; `false` decodes named composite encodings through a bundled predefined CMap first, `UseWinAnsiFallback = false` rejects unresolved mappings instead of emitting fallback characters, and `AdjustKerningFromTJ` controls positioned advances between strings in `TJ` arrays. Load settings and parser budgets can be copied with `Clone()`.

`result.ExtractMarkdown()` uses canonical reading order and emits detected tables once, including tables reconstructed from OCR geometry. `result.ExportStructured(PdfStructuredExportFormat.Json)` preserves positioned `lines` and includes canonical page `text` and detected `tables`. Each table contains its source kind, coordinate space, vertical bounds and original cell `rows`; these additive fields retain the `officeimo.pdf.logical.v1` schema identifier.

For documents with many embedded images, `pdf.Images.Visit(image => { ... }, cancellationToken)` processes images one at a time. Inside the callback, `image.CopyTo(output, cancellationToken)` copies its file bytes to a stream without cloning the payload. Check `image.IsImageFile` before saving it as a standalone image file.

When the application needs only one embedded file, select its metadata from `pdf.Inspect().Attachments` and call `pdf.Attachments.Extract(selected, maxDecodedBytes)`. This bounds the selected decoded payload and avoids decoding the other files. `pdf.Attachments.Remove(selected)` removes the matching file specification when more than one attachment uses the same display name.

Attachment edits apply `PdfLoadOptions.Limits.MaxTotalAttachmentBytes` to the aggregate payload of the target collection. `Add` and `Replace` reject an oversized target with `OfficeLimitExceededException` before cloning the new payload or rewriting the PDF. A rejected operation leaves the edit session unchanged, so the callback can remove another attachment or choose a smaller replacement. Load the source with an explicit larger limit when the intended collection exceeds the default 256 MiB. This payload limit does not represent peak process memory; defensive snapshots and rewrite validation can retain additional copies.

`PdfDocument.Read(...)` is the only semantic reconstruction entry point. Both profiles return `PdfDocumentReadResult`; they do not maintain separate logical models. `Structured` adds document-wide tagged-PDF, outline, repeated-edge, heading-tier, hierarchy, and continuation evidence. `Fast` keeps the same page pipeline and result contract while omitting optional document-wide enrichment:

```csharp
PdfDocumentReadResult selected = pdf.Read(new PdfLoadOptions {
    Profile = PdfReadProfile.Fast,
    PageSelector = OfficePageSelector.Parse("1-2,5")
});
```

Every built-in semantic stage observes the supplied cancellation token while it works, not only between pages. Custom pipeline stages receive the same token and work-budget context. `PdfUnderstandingPipelineOptions.MaxWorkUnitsPerPage` and `MaxDocumentWorkUnits` bound geometry comparisons, recursive partitioning, and document-wide evidence; over-complex input fails with `OfficeLimitExceededException`, whose `LimitName` is `MaxWorkUnitsPerPage` or `MaxDocumentWorkUnits`, instead of continuing unbounded work. Reading painted table borders is counted apart, up to the same value: a page that needs more keeps the tables read from its text and reports the skipped borders.

Structured reads associate tagged list bodies with their nearest `LI`, including text inside paragraph and link descendants. A `Lbl` supplies the marker; item text excludes it. Nested items keep separate bodies and nesting levels, and an item spanning pages has one fragment per page. Paragraph, heading, and table classifications remain available. Text exports preserve headings, tables, and unrelated content on shared lines instead of repeating them inside a flattened list item.

Markdown exports turn tagged notes (`Note` and `FENote`) into footnotes: the mark in the text becomes `[^1]`, and the definition follows the last page the note is printed on, with the parts continued on later pages joined. A note whose mark is not found or stands only in a table cell, or that holds a list or a table, stays in the page text. A mark that is printed again leads to the same note: Markdown repeats the reference, and a Word import adds a cross-reference to the note.

Structured reads also find notes that no tag links, on pages that are not rotated: smaller text at the foot of a page or column becomes a footnote when it starts with a mark that is raised in the text above it. The lines of both kinds of notes are in `PdfLogicalPage.Footnotes`. A note is one entry of `Paragraphs` on every page it is printed on, or one for each paragraph its tags name and for each item of a list in a note without tags. A tagged note that holds a list or a table keeps those instead. Lists of notes at the end of a document, notes of tables and small print without a mark stay ordinary text.

Each page result exposes `ImagePlacements` and one `ImageRegion` per placement invocation. Regions retain placement geometry and paint order, associate nearby caption elements through vertical proximity and horizontal alignment only when the image has a non-transparent, clipped intersection with the page, and expose confidence plus stable evidence codes. Structured reads also use tagged-PDF Figure ownership, including marked content inside Form XObjects, and retain the owning Figure's alternate text. An unambiguous tagged structure relationship also binds a direct child caption, or a boundary caption under a parent that has exactly one Figure, without depending on caption wording or page proximity. Multi-figure structures remain unassociated unless their ownership is explicit. Artifact-marked images remain extractable but do not inherit structural Figure ownership.

```csharp
foreach (PdfLogicalPage page in result.Pages) {
    foreach (PdfUnderstandingImageRegion region in page.Analysis.ImageRegions) {
        Console.WriteLine(
            $"{region.Placement.X}, {region.Placement.Y}: " +
            $"figure={region.IsFigure}, caption={region.Caption?.Region.Text}");
    }
}
```

Set `PdfUnderstandingPipelineOptions.ImageRegionDetection` to replace the association stage. A custom stage must return exactly one region for each input placement and may associate captions only from the semantic-stage result. The built-in stage does not inspect language-specific caption words. `MaxImageCaptionCandidatesPerPage` bounds viable image-caption edges before matching and sorting, so adversarial overlap fails with a typed read limit.

`Read()` omits an entire native text run when its font resource is missing or its character codes cannot be mapped to Unicode. The omitted run does not enter `Text`, Markdown or tables. `TextDecodingDiagnostics` reports `MissingFontResource` or `UnmappableText` with the source page and font path; check it when complete text extraction matters:

```csharp
foreach (PdfFontInspectionDiagnostic warning in result.TextDecodingDiagnostics) {
    Console.Error.WriteLine($"Page {warning.PageNumber}, {warning.ResourcePath}: {warning.Code} — {warning.Message}");
}
```

Supported font encodings and valid `/ActualText` replacements remain readable; a missing ToUnicode map alone does not imply failure. OCR-merged results retain warnings about omitted native text.

`Read()` can throw `PdfUnsupportedTextMappingException` for an unsupported font mapping. Opt in to recover other readable text on the same page during inspection:

```csharp
PdfInspectionReadResult recovered = pdf.ReadForInspection(new PdfLoadOptions {
    RecoverDecodableTextForInspection = true
});
Console.WriteLine(recovered.Document.Text);
```

Check `PageOutcomes` and `Document.TextDecodingDiagnostics` before relying on the result. A partially read page with an unsupported font mapping reports `UnmappableText` and retains the mapping failure. When a page content filter such as FlateDecode reports damaged data, inspection can recover text from leading streams and reports `DamagedContentStream`. In either case, `CompletedAllSelectedPages` is false.

### Extract text inside a crop box

A page crop box changes the displayed region. The original text outside that region stays in the file. To read only complete text spans inside the crop box, apply the filter during extraction.

```csharp
using var document = PdfDocument.Load("cropped.pdf");
string text = document.ExtractText(new PdfTextLayoutOptions().CropBoxOnly());
```

The filter uses the intersection of each page’s CropBox and MediaBox. It omits a whole span when its estimated bounds cross an edge. It does not check whether another object covers the text. The same layout option works with `ExtractStructuredPages`. This leaves the source untouched and provides no redaction.

Use `Pages.SetCropBox` to change the displayed region while preserving selectable text. `Pages.DestructiveCrop` rebuilds the selected pages as images. Extract the text before that operation, or use OCR on the resulting images.

`PdfDocument.ExtractText()` keeps the readable text of a document whose content is only partly damaged. With the default lenient `ParsingMode`, it leaves out a text run whose font codes have no Unicode mapping (the whole run, never replacement characters) and a page content stream that cannot be decoded, and returns what it can read of the rest of the document. A run left out this way still moves the text position by its glyph widths. When a composite font's operand ends partway through a code, its width is unknown, so later runs that continue from it are left out too, even when their codes map; extraction resumes at the next explicit text position, line move or text object. `Read()` keeps the readable characters of a partly mapped run, puts U+FFFD where a visible character has no mapping, and still reports the run in its diagnostics. A skipped stream also takes its operators out of the page: when it held the `EMC` that closes an artifact scope opened in an earlier stream, the text after it is read as artifact text and left out as well. These still fail the call: an unmapped code in text that adds to the clipping path (text rendering modes 4 to 7), a page content stream with a CCITTFax or JBIG2 filter, read limits, passwords and permission restrictions. Use `ReadForInspection` with `RecoverDecodableTextForInspection` to see which pages and fonts were affected, or set `ParsingMode = PdfParsingMode.Strict` to make these defects throw.

To include interactive form values in Markdown, enable the widget section. It is separate from `result.Text`, which reads the page content:

```csharp
string withFields = result.ExtractMarkdown(new PdfLogicalMarkdownOptions {
    IncludeFormWidgets = true
});
```

### Low-level text extraction with inline scripts

`PdfReadPage.ExtractText()` keeps adjacent, smaller-font superscripts and subscripts with a unique base line. For example, the following document extracts as `m-1 tail` followed by `H2O`:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

byte[] bytes = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = OfficeIMO.OfficeLength.Points(18) })
    .Compose(document => document.Content(content => content
        .Paragraph(p => { p.AddText("m"); p.AddText("-1").Superscript(); p.AddText(" tail"); })
        .Paragraph(p => { p.AddText("H"); p.AddText("2").Subscript(); p.AddText("O"); })))
    .ToBytes();

string text = PdfDocument.Load(new MemoryStream(bytes)).Pages[0].ExtractText();
```

The shared layout uses transformed text dimensions for script attachment and respects explicit breaks in logical fragment order. It leaves ambiguous anchors, distant runs and ordinary neighboring rows separate. Setting either `PdfTextLayoutOptions.LineMergeToleranceEm` below `0.6` or `LineMergeMax` below `OfficeLength.Points(2.5)` retains baseline-only grouping. This is a conservative reading-order rule, not mathematical reconstruction. The separate semantic understanding pipeline used by `PdfDocument.Read()` retains its own line grouping.

When a closed `/ActualText` replacement maps completely to visible glyphs on one forward baseline, low-level line construction uses the complete painted extent for spacing and script attachment. `PdfTextSpan.Advance`, glyph evidence, clipping and edit geometry retain their original paint values. Incomplete or ambiguous mappings, mixed fonts or streams, incompatible transforms or clips, and backward or multiline paint retain the conservative span extent.

### Inspect fonts, image paint, and cross-page continuations

The font inventory reports every unique declared font dictionary and every page or nested Form XObject resource path that references it. Embedded OpenType and TrueType programs are parsed through the same bounded font engine used by PDF generation. The parsed glyph count describes the embedded program; it is not a count of glyphs painted by the page.

```csharp
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("annual-report.pdf");
PdfDocumentReadResult result = pdf.Read();
PdfFontInventory fonts = pdf.Resources.Fonts();

foreach (PdfFontInfo font in fonts.Fonts) {
    Console.WriteLine($"{font.FamilyName}: embedded={font.IsEmbedded}, subset={font.IsSubset}");
    if (font.EmbeddedOpenTypeInfo is PdfOpenTypeFontInfo program) {
        Console.WriteLine($"Program glyphs: {program.GlyphCount}; Unicode mappings: {program.UnicodeScalarCount}");
    }
}

IReadOnlyList<PdfImagePlacement> placements = pdf.Images.GetPlacements();
foreach (PdfImagePlacement placement in placements) {
    Console.WriteLine(
        $"Page {placement.PageNumber}: {placement.Width} x {placement.Height}, " +
        $"opacity={placement.EffectiveOpacity}, blend={placement.EffectiveBlendMode}, clipped={placement.Clip is not null}");
}

IReadOnlyList<PdfLogicalParagraphContinuationGroup> paragraphs =
    result.GetParagraphContinuationGroups(new PdfLogicalParagraphContinuationOptions {
        MinConfidence = 0.80
    });
IReadOnlyList<PdfLogicalTableContinuationGroup> tables =
    result.GetTableContinuationGroups(new PdfLogicalTableContinuationOptions {
        MinConfidence = 0.80
    });

foreach (PdfLogicalParagraphContinuationGroup paragraph in paragraphs.Where(item => item.SpansPages)) {
    Console.WriteLine($"Paragraph {paragraph.FirstPageNumber}-{paragraph.LastPageNumber}: {paragraph.Confidence:P0}");
}
foreach (PdfLogicalTableContinuationGroup table in tables.Where(item => item.SpansPages)) {
    Console.WriteLine($"Table {table.FirstPageNumber}-{table.LastPageNumber}: {table.TotalRowCount} rows");
}
```

Cross-page recovery is conservative. It joins only adjacent boundary items with compatible geometry and content evidence, returns confidence and evidence flags, and leaves the original page-local logical model unchanged. Embedded program bytes are returned only when `IncludeEmbeddedProgramBytes` is explicitly enabled and remain subject to both `MaxEmbeddedProgramBytes` per font and `MaxTotalDecodedFontBytes` across embedded programs and ToUnicode maps. ToUnicode per-map and aggregate limit outcomes have separate diagnostics and inventory counts, so resource limits are not reported as malformed maps. Nested Form XObject discovery deduplicates shared resource contexts by their shallowest reachable depth and is bounded by `MaxFormResourceTraversals`. For image paint inspection, `AuthoredBlendMode` is null when the normal PDF default was not declared and retains an explicit or inherited authored `Normal` value.

The predefined Adobe CMaps of the Adobe-GB1, Adobe-CNS1, Adobe-Japan1, Adobe-Korea1 and Adobe-KR character collections use bundled Adobe character maps for text extraction, redaction search and rendering when the font has no `ToUnicode` map. They include the legacy encodings such as `GBK-EUC-H`, `B5pc-H`, `90ms-RKSJ-H` and `KSCms-UHC-H`, the Unicode encodings such as `UniGB-UTF16-H`, `UniJIS-UTF8-H` and `UniKS-UCS2-H`, and their vertical and half-width variants. Codes are split by each CMap's codespace ranges, so one-byte ASCII, two-byte ideographs and four-byte UTF-16 surrogate pairs can share a string. The font's Adobe character collection must match the encoding. Widths are read by the mapped CID, so precise removal preserves neighboring text positions. Each CMap is decompressed from the package the first time a document names it; no external executable or download is required. See [third-party notices](../Sources/OfficeIMO.Pdf/THIRD-PARTY-NOTICES.md) for source and license information.

Managed previews of unembedded Adobe CJK faces use installed script-capable substitutes when available. No replacement fonts are bundled. Rendering retains the font-substitution diagnostic: readable text does not establish identical outlines, regional glyph forms or appearance. Supply matching fonts during `ToDrawing()` projection when a controlled rendering profile is required.

With the default `PreferToUnicode = true`, an explicit `ToUnicode` map takes precedence. A composite font code that the map does not cover, or every code when the font has no map, is read through the font's own character data: first the Adobe character collection named by the descendant font (Adobe-GB1, Adobe-CNS1, Adobe-Japan1, Adobe-Korea1 or Adobe-KR; with `Identity-H` or `Identity-V` the code is the CID), then the embedded font program, through the TrueType Unicode cmap and `CIDToGIDMap` or the glyph names of a name-keyed CFF program. A `/ToUnicode /Identity-H` name reads each code as its own UTF-16 value. With `PreferToUnicode = false`, `ToUnicode` is not consulted. An embedded encoding CMap stream contributes its own one- to four-byte codespace and CID ranges over a predefined `usecmap` parent, so text in UTF-8 style CMaps is split into the codes its `ToUnicode` map describes even when the collection has no bundled map. A named-encoding code that none of these sources maps is refused: `Read()` and strict extraction throw `NotSupportedException`, lenient `PdfDocument.ExtractText()` leaves the run out, and redaction planning reports an error instead of interpreting the character codes as WinAnsi text. An `Identity-H` or `Identity-V` code that no source maps is left out of lenient `PdfDocument.ExtractText()`; `Read()` also omits that run and reports `UnmappableText`, and strict extraction keeps it as one character holding the code's value when `UseWinAnsiFallback` is enabled (the default) and throws `NotSupportedException` when it is not. Supply a PDF with a supported encoding or an explicit Unicode map before using those text operations. Logical extraction still uses explicit `ActualText` and excludes artifacts by default. Redaction review requires mappings for painted text even under `ActualText` or artifacts. Area-based redaction and image removal also reject a blocked inspection plan, including unsupported text on an unselected page. Redaction refuses before painting marks or replacing output files and streams. Unused font resources do not block extraction.

Text extraction excludes PDF artifact marked content by default, which is the logical-text behavior expected for decorative headers, footers, and chart labels. Opt into visual text when those marked artifacts are part of the required payload:

```csharp
PdfDocument visualTextPdf = PdfDocument.Load("spreadsheet-export.pdf", new PdfLoadOptions {
    IncludeArtifactText = true
});

PdfDocumentReadResult visual = visualTextPdf.Read();
IReadOnlyList<string> visualTextByPage = visual.Pages
    .Select(page => string.Join('\n', page.TextBlocks.Select(block => block.Text)))
    .ToArray();
```

Image-only and mixed pages use the optional `OfficeIMO.Pdf.Ocr` integration with any `OfficeIMO.Ocr.IOcrEngine`. This keeps OCR contracts, process execution, Tesseract, cloud SDKs, and native runtimes outside the base PDF graph. Accepted words are normalized to cropped, rotated visual page coordinates, de-duplicated against native text, and projected into the same logical model used by reverse converters:

```csharp
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

static async Task<PdfDocumentReadResult> ReadWithOcrAsync(
    string path,
    IOcrEngine engine) {
    PdfOcrMergeResult ocr = await PdfDocument.Load(path)
        .ReadWithOcrAsync(engine, new PdfOcrMergeOptions {
            MinConfidence = 0.75
        });

    Console.WriteLine(ocr.AcceptedWordCount);
    return ocr.Document;
}
```

`NativeDocument` retains the native-only view for overlap evidence and comparison. Every parsed text block and inferred table exposes native-or-OCR provenance; OCR text also retains provider confidence and direct visual bounds. OCR table evidence requires repeated aligned columns, compact cell content, and stable row rhythm, so ordinary two-column prose remains separate reading-order content. The work is bounded by the OCR merge budgets and the shared `ReadOptions` pipeline limits. Word, Excel, PowerPoint, HTML, RTF, ODT, ODS, and ODP packages consume `Document` directly through their existing logical-PDF overloads. See the [`OfficeIMO.Pdf.Ocr` README](../Sources/OfficeIMO.Pdf.Ocr/README.md) for installation, searchable output, providers, and resource limits.

Native and hierarchy-free OCR text use the same direction policy. Automatic mode selects the page's first strong Unicode direction; set an explicit policy when a page is ambiguous or its dominant direction is known:

```csharp
PdfDocumentReadResult rtl = PdfDocument.Load("arabic-report.pdf").Read(
    new PdfLoadOptions {
        LayoutOptions = new PdfTextLayoutOptions {
            ReadingDirection = PdfReadingDirection.RightToLeft
        }
    });
```

Table schema remains evidence-based. Tagged header roles or distinct header typography can establish the first row as a header. Otherwise `SchemaKind` is `Unknown`, every source row remains data, and `Columns` contains empty names; the parser does not invent translated or English column labels.

Structured reads, the default profile, read tagged tables from their structure when the catalog declares `/MarkInfo /Marked true`. Each `TH` and `TD` takes its text from the marked content it references, so wrapped lines join into one cell value and cells keep their grid position whatever their spacing on the page. `RowSpan` and `ColSpan` place cells on the grid: the spanning cell holds the text and reports `RowSpan` or `ColumnSpan` on `PdfLogicalTableCell`, and the positions it covers stay empty with `IsCoveredBySpan`. Rows and columns that hold no text anywhere in the table are dropped; a row span that starts in a dropped row starts on the first remaining row it covers, and empty cells inside the remaining grid stay. `THead` rows, or a first row of `TH` cells, become the header; stacked header rows join each column's texts top to bottom into its name and stay out of the body rows. A label that spans several columns is part of the name of each of them, except a label over the whole table, which stays with the first column. When the header is repeated on later pages, each page's table starts with it; otherwise later pages take their column names from it. Segments of one `Table` element on consecutive pages with the same column count form one continuation group, whatever their position on the page and whatever other tables sit between them, so Excel export writes them as one table; a page without a segment, or a change in column count, starts a new group. Word export merges spanned cells; Excel tables cannot hold merged cells, so covered positions stay empty there.

Tagged reconstruction is skipped, and geometric detection reads the page as it would without tags, when its tags do not hold together: children other than row groups, rows and cells, overlapping spans, a row whose cells reference content on two pages, cells that reference marked content the page does not contain, rows whose cell order contradicts the cells' positions, or no row with two filled cells (a layout table). `PdfDocumentReadResult.TaggedTableDiagnostics` lists each skipped table with its page and reason; geometry may or may not find a table there. Files without `/Marked true` skip this step and use geometry only.

The structured reader handles repeated column gutters, mixed Latin/Hebrew/Arabic fragments, and dominant quarter-turn text layouts while retaining source-page geometry. Invisible searchable-text boxes use their selection geometry for line and table recovery. Reconstructed columns expose full source-page rectangles in `PdfLogicalTableColumn.VisualBounds`; at 90 or 270 degrees, distinct columns can share the same X projection in `From` and `To`. Continuation matching uses their actual progression axis. For OCR providers that merge columns into one line, opt into [`ReconstructLayout`](../Sources/OfficeIMO.Pdf.Ocr/README.md#reconstruct-columns-and-mixed-direction-text). The [Pango/Cairo layout corpus](../Sources/OfficeIMO.TestAssets/MultilingualLayout/README.md) records exact fixture coverage and recognition limits.

### Inspect before automating

```csharp
PdfDocument pdf = PdfDocument.Load("incoming.pdf");

var inspection = pdf.Inspect();
Console.WriteLine($"Pages: {inspection.PageCount}");
Console.WriteLine($"Links: {inspection.LinkAnnotationCount}");
Console.WriteLine($"Forms: {inspection.FormFields.Count}");
Console.WriteLine($"Active content: {inspection.HasActiveContent}");

foreach (var page in inspection.Pages) {
    Console.WriteLine($"{page.PageNumber}: {page.Width} x {page.Height}");
}

PdfMutationPortfolioReport mutations = pdf.AssessMutations();
PdfRenderCompatibilityReport rendering = pdf.AssessRenderCompatibility();
Console.WriteLine($"Executable mutation families: {mutations.ExecutablePlans.Count}");
Console.WriteLine($"Render capability findings: {rendering.DiagnosticCount}");

foreach (PdfMutationPlan blocked in mutations.BlockedPlans) {
    Console.WriteLine($"{blocked.Operation}: {string.Join(", ", blocked.BlockerCodes)}");
}
```

Pass your job's cancellation token to `pdf.AssessMutations(cancellationToken)` when assessing large documents or a document collection. The assessment checks cancellation while collecting requests, during parsing and preflight, and between individual plans. Each plan retains its own blocker codes; a blocked page edit does not mean that metadata updates, form filling, or signing are also blocked.

### Inspect and preflight before rewriting

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("incoming.pdf");
PdfDocumentPreflight preflight = pdf.Analyze().Preflight;

if (!preflight.Can(PdfPreflightCapability.ManipulatePages)) {
    foreach (string diagnostic in preflight.GetCapabilityDiagnostics(PdfPreflightCapability.ManipulatePages)) {
        Console.WriteLine(diagnostic);
    }
}

using PdfDocument result = pdf.Pages.Extract(OfficePageSelector.FromRange(1, 2));
result.Save("incoming-first-pages.pdf");
```

### One health and capability view

```csharp
PdfAnalysisReport analysis = PdfDocument
    .Load("incoming.pdf")
    .Analyze(PdfComplianceProfile.PdfA2B);

Console.WriteLine($"Pages: {analysis.Info.PageCount}");
Console.WriteLine($"Readable: {analysis.CanRead}");
Console.WriteLine($"Rewrite safe: {analysis.CanRewrite}");
Console.WriteLine($"Healthy: {analysis.IsHealthy}");

foreach (PdfDiagnosticFinding finding in analysis.Diagnostics.Findings) {
    Console.WriteLine($"{finding.Severity}: {finding.Code} — {finding.Message}");
}
```

### Prepare a file for sharing

#### Remove hidden data before sharing

PDF uses the same hidden-data contract as Word, Excel, PowerPoint, OpenDocument and EPUB. `InspectHiddenData()` changes nothing; `RemoveHiddenData(options)` returns an `OfficeHiddenDataResult` with the cleaned bytes and one finding per item, each with its `Outcome`. The loaded `PdfDocument` is not changed.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument incoming = PdfDocument.Load("incoming.pdf");
OfficeHiddenDataReport preview = incoming.InspectHiddenData();
foreach (OfficeHiddenDataFinding finding in preview.Findings) {
    Console.WriteLine($"{finding.Kind} at {finding.Location}: {finding.Description}");
}

OfficeHiddenDataResult result = incoming.RemoveHiddenData(new OfficeHiddenDataOptions {
    Kinds = OfficeHiddenDataKinds.Default | OfficeHiddenDataKinds.Attachments | OfficeHiddenDataKinds.Bookmarks
});
File.WriteAllBytes("shared.pdf", result.ToBytes());
```

| Kind | PDF content |
| --- | --- |
| `DocumentProperties` | User-authored Info fields (author, title, subject, keywords, creator and custom keys) and the catalog XMP packet. Producer, creation and modification dates, and trapping status remain |
| `Comments` | Comment and markup annotations. Link, Widget and file attachment annotations remain, and rich media counts as active content |
| `ActiveContent` | JavaScript, Launch, SubmitForm, GoToR, GoToE, ImportData, Movie, Rendition and RichMedia actions, links and catalog URI bases with a scheme other than `http`, `https`, `mailto` or `tel`, and RichMedia, Movie, Sound, Screen and 3D annotations |
| `Attachments` (opt-in) | Embedded and associated files and file attachment annotations |
| `Bookmarks` (opt-in) | The document outline |
| `HiddenContent` (opt-in) | Optional-content (layer) definitions and associations |
| `Provenance` | Content Credentials stored as associated files |

`OfficeHiddenDataKinds.Default` removes metadata, comments and active content. Attachments, bookmarks and layers are opt-in because they are part of what readers use. Removing layer definitions keeps the drawing and text operators that belonged to a layer as ordinary page content; use content-safety inspection and verified redaction when the page content itself must go.

Removal is one full rewrite. The output is inspected again and the call throws when a selected item remains or when anything outside the selection changed, so a returned result is verified. Content Credentials sign the whole file and cannot stay valid after the rewrite, so they are always removed and their finding's `Note` says so; use `PdfProvenance.Remove` to change only provenance. Signed PDFs are refused, because the rewrite would invalidate their signatures. `OfficeDocument.RemoveHiddenData` and `OfficeDocument.Inspect` with `IncludeHiddenData` cover `.pdf` files in the same way.

#### Read and edit named document JavaScript

```csharp
using OfficeIMO.Pdf;

PdfDocument document = PdfDocument.Load("input.pdf");

foreach (PdfJavaScript script in document.JavaScript.List()) {
    Console.WriteLine(script.Name);
}

PdfJavaScriptEditResult edited = document.JavaScript.Edit(scripts => scripts
    .AddOrReplace("Initialize", "this.zoom = 100;")
    .Remove("Obsolete"));

File.WriteAllBytes("output.pdf", edited.ToBytes());
```

Script names use exact, case-sensitive matching. Editing preserves untouched name-tree entries and action data, then reads the saved artifact back before returning it. Per-script, script-count, and aggregate-byte limits come from `PdfLoadOptions.Limits`. Document JavaScript is active content: `RemoveHiddenData` removes it by default, and full-rewrite edits are blocked for encrypted or signed inputs rather than weakening their security or revision contracts.

#### Concealed-content inspection and cleanup

`pdf.InspectContentSafety()` inspects a loaded `PdfDocument` and reports non-painting text render modes, effective transparency, clipping, tiny/zero/off-canvas geometry, paint-order-resolved low contrast, hidden annotation and form-widget values, text inside layers hidden by the default optional-content configuration, and Unicode evidence from decoded spans. `pdf.RemoveSelectedContent(selection)` physically removes exact selected spans from that document and can rewrite reviewed Unicode ranges in ordinary painted or painted low-contrast spans while verifying neighboring text restoration. Hidden layer, annotation, and widget findings remain report-only because their container semantics cannot be safely converted into an exact text edit. Encrypted and signed PDFs are rejected.

#### Inspect and remove content provenance

```csharp
using OfficeIMO.Pdf;
using OfficeIMO.Provenance;

OfficeProvenanceReport report = PdfProvenance.InspectFile("input.pdf");
OfficeProvenanceRemovalResult result = PdfProvenance.RemoveFile("input.pdf", "clean.pdf");
```

The PDF owner recognizes the standards-defined embedded file with media type `application/c2pa` and `/AFRelationship /C2PA_Manifest`. Removal uses a bounded, targeted object-graph rewrite that leaves unrelated attachment associations in place. Malformed indirect-object candidates remain untouched unless the caller disables `RequireStructurallyValidCarrier`; direct file-spec dictionaries are inspected but cannot be removed safely. A signed PDF is never silently rewritten or stripped; handle its signature through an explicit PDF signature workflow first. Optional cryptographic C2PA verification is provided by `OfficeIMO.Security`.

## Organize pages

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument input = PdfDocument.Load("input.pdf");
using PdfDocument output = input.Pages.Extract(OfficePageSelector.Parse("1-2,4"));
output.Append("appendix.pdf");
output.UpdateProperties(new PdfDocumentProperties { Title = "Merged report" });
output.Stamp.Text("Reviewed");
output.Save("output.pdf");

PdfDocumentReadResult read = PdfDocument.Load("output.pdf").Read();
string text = string.Join('\n', read.Pages.SelectMany(page => page.TextBlocks).Select(block => block.Text));
```

`Load(...)` is the one entry point for byte arrays, files, and streams. It enforces the same `PdfLoadOptions` limits before buffering, snapshots caller input once, and reuses one parsed document across read, inspection, preflight, diagnostic, optimization, signature, and compliance operations. Edits change the loaded document, and `Save()` writes it back to the file it was loaded from, so save to another path to keep the original. `Pages.Extract`, `Split` and the imposition methods return new documents. Signed, protected or unsupported inputs can restrict which changes are allowed. Read the operation result before publishing the output.

### Merge, reorder, delete, duplicate, move, and rotate

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument packet = PdfDocument.Load("packet.pdf");
packet.Append("appendix.pdf");
packet.Pages.Remove(OfficePageSelector.Parse("2,5-6"));
packet.Pages.Duplicate(OfficePageSelector.From(1));
packet.Pages.Move(insertBeforePageNumber: 3, OfficePageSelector.FromRange(7, 8));
packet.Pages.Rotate(90, OfficePageSelector.From(4));
packet.UpdateProperties(new PdfDocumentProperties { Title = "Cleaned packet" });
packet.Save("packet-clean.pdf");
```

Page numbers in selectors are one-based, while `Read().Pages` and `PdfDocumentInfo.Pages` are zero-based lists.

Use `PdfPageReorderPlan.Move(pageCount, insertBeforePageNumber, selectedPages)` to preview a move without rewriting the document. `SourcePageNumbers` gives the full proposed order, `GetOutputPageNumber(sourcePageNumber)` locates a page after the move, and `HasChanges` identifies a no-op. `Shift(pageCount, towardStart, selectedPages)` moves each selected run one position. Apply the proposed order with `document.Pages.Reorder(plan.SourcePageNumbers.ToArray())`; the document's normal mutation policy still applies. Plans describe page positions, so regenerate them when the source document changes. `OfficePageSelector.Parse("2-4,7").Resolve(pageCount)` resolves ranges with bounds checking and preserves caller order and repeated pages.

Load each source document, then merge the ordered models:

```csharp
using var first = PdfDocument.Load("first.pdf");
using var second = PdfDocument.Load("second.pdf");
first.Append(second);
first.Save("merged.pdf");
```

Tagged inputs keep their existing headings, reading order, language and page relationships. Repeated inputs receive separate structure identities. Plain pages stay plain: adding them does not create accessibility tags. A primary document that declares PDF/UA rejects untagged additions. Validate the saved result against the intended profile and review its reading and navigation behavior.

`Pages.Insert`, `Pages.Append`, and `Pages.Prepend` keep ordinary AcroForm fields live, including when the same source is imported repeatedly. Existing names stay unchanged; incoming collisions receive deterministic suffixes such as `Shared_source2` and `Shared_source2_2`. Hierarchical fields keep their real parent dictionaries; a colliding namespace is renamed once, so siblings remain together (for example, `Parent_source2.First` and `Parent_source2.Second`). Extraction and page organization retain surviving widgets and prune removed pages from field trees and calculation order. Form appearances, default resources and `NeedAppearances` are retained.

A merge without explicit options keeps its historical `Forms = KeepPrimary` default, which removes incoming fields and widgets. Choose `Forms = PdfMergeStructureMode.Combine` to retain fields from every source. Tagged-form page import, XFA page rewrites, and renaming colliding fields with actions are refused. Signatures, DocMDP and usage rights retain their rewrite restrictions.

When combining tagged forms, choose `Forms = PdfMergeStructureMode.Combine` and `FormFieldCollisions = PdfMergeCollisionMode.RenameIncoming` in `PdfMergePolicy`. Policies that discard tagged widgets are rejected so their accessibility links cannot silently point to removed fields.

Tagged merges retain primary metadata and bookmarks. Dropping or combining those structures is rejected before assembly because their editors do not yet preserve tags. Every attachment policy works with tagged inputs. Files associated with a structure element, page or annotation belong to that content's source: a kept file stays linked, a renamed file stays linked under its new name, and a dropped file loses its association too.

Encrypted merge inputs keep independent authentication settings. Owner authorization is honored automatically. A user password follows the PDF permission bits unless the caller explicitly opts into ignoring those restrictions:

```csharp
PdfDocument first = PdfDocument.Load("first.pdf", new PdfLoadOptions {
    Password = "first-owner-password"
});
PdfDocument second = PdfDocument.Load("second.pdf", new PdfLoadOptions {
    Password = "second-user-password",
    PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions
});

PdfMergeReport report = null!;
first.Append(second, new PdfMergeOptions { OnReport = value => report = value });
first.Save("merged.pdf");
Console.WriteLine(report.OutputHasEncryption); // False
Console.WriteLine(report.Sources[1].PermissionRestrictionsIgnored); // True
```

`IgnoreRestrictions` is an authenticated permission override, not password recovery. The document must still decrypt with the supplied password; an unknown or incorrect password remains an error. Full rewrites of signed PDFs remain blocked because they would invalidate existing signatures.

### Split and extract pages

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument source = PdfDocument.Load("packet.pdf");

source.Pages.Extract(OfficePageSelector.FromRange(1, 3))
    .Save("cover-and-summary.pdf");

IReadOnlyList<PdfDocument> singlePageDocuments = source.Pages.Split();
for (int index = 0; index < singlePageDocuments.Count; index++) {
    singlePageDocuments[index].Save($"packet-page-{index + 1:000}.pdf");
}

IReadOnlyList<PdfDocument> selectedRanges = source.Pages.Split(new[] {
    OfficePageSelector.FromRange(1, 2),
    OfficePageSelector.FromRange(5, 6)
});
selectedRanges[0].Save("packet-front.pdf");
selectedRanges[1].Save("packet-evidence.pdf");
```

For document-relative expressions such as `last,1,last`, resolve the immutable `OfficePageSelector` against the inspected source page count. The overload `selector.Resolve(pageCount, maxPages: 100)` rejects a selection before retaining more than 100 output pages, including repeats. Host workflows use this bound before extraction or OCR and keep the source separate from the output.

Extraction and splitting keep the source's bookmarks, named destinations, link annotations and actions for the pages they keep, including when the source stores its objects in object streams behind cross-reference streams; the output is written the same way as its source. Bookmarks keep their order, nesting, open state and non-navigation actions. A bookmark whose destination page is left out is removed, or kept without a destination when some of its children remain. Named destinations, links and go-to actions that lead to pages left out are removed. Each removal is a sentence in the output's last pipeline step:

```csharp
using PdfDocument front = source.Pages.Extract(OfficePageSelector.FromRange(1, 3));
foreach (string change in front.Pipeline.Steps[front.Pipeline.Steps.Count - 1].Diagnostics)
    Console.WriteLine(change); // Bookmark "Results" was removed because its destination page is not in the output.
```

Extraction refuses signed, certified and usage-rights documents, XFA forms, encrypted documents without the required permission, sources with unreadable objects and unencrypted sources with inconsistent object references. `PdfMutationBlockedException` carries the plan, whose blockers name each reason; `PlanMutation(PdfMutationOperation.ExtractPages)` returns the same plan without extracting.

To place source pages on printable sheets, use the same page import engine for N-up or duplex booklet output:

```csharp
var nup = source.Pages.ImposeNUp(new PdfNUpOptions(new OfficePageSize(OfficeIMO.OfficeLength.Points(842), OfficeIMO.OfficeLength.Points(595)), columns: 2, rows: 1));
nup.ToDocument().Save("packet-two-up.pdf");

var booklet = source.Pages.ImposeBooklet(new PdfBookletOptions(new OfficePageSize(OfficeIMO.OfficeLength.Points(842), OfficeIMO.OfficeLength.Points(595))));
booklet.ToDocument().Save("packet-booklet.pdf");
foreach (var placement in booklet.Placements)
    Console.WriteLine($"Source {placement.SourcePageNumber}: sheet side {placement.SheetPageNumber}, column {placement.Column}");
```

Booklet pages are ordered front then back for each physical sheet. Missing pages are blank-padded to a multiple of four. Set `RightToLeft` for reverse reading order; printer duplex edge, creep, and bleed settings remain with the print workflow. Both operations import page content as vector Form XObjects, but do not carry source annotations, forms, structure tags, or selected TrimBox, BleedBox, and ArtBox boundaries onto the new sheets; their visible appearances may also be omitted. Set `AllowSourceFeatureLoss = true` to accept that loss and inspect `SourceFeatureLoss` on the result. Set `MaxOutputBytes` on either layout option to bound retained page content and the finished PDF (256 MiB by default). Signed sources are rejected by default; set `SignaturePolicy = PdfImpositionSignaturePolicy.CreateUnsignedDerivative` to create an unsigned source derivative first. The result reports `RemovedSignatureCount`, and the original signed PDF remains unchanged. Layered PDFs are rejected because their visibility settings cannot yet be preserved on imposed sheets.

### Rotate pages and change page boxes

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument source = PdfDocument.Load("packet.pdf");
source.Pages.Rotate(90, OfficePageSelector.Parse("1,3-5"));
source.Save("packet-rotated.pdf");

source.Pages.SetPageBox(
    PdfPageBoundaryBox.CropBox, 20, 20, 575, 822, OfficePageSelector.From(1));
source.Save("packet-cropped.pdf");
```

Rotation sets an absolute angle in multiples of 90 degrees, normalized to 0, 90, 180, or 270. A page that inherits rotation receives its own override; other pages keep their rotation. `Pages.Rotate(...)` changes the loaded document in place.

Use `Pages.RotateBy(90, OfficePageSelector.From(1, 3))` to turn pages relative to their current effective rotation. Repeated clockwise turns advance through 90, 180, 270, and 0 degrees. Each selected page resolves its own inherited angle, and an append-only turn writes all selected page overrides in one revision.

Selectors such as `"odd"`, `"last"`, and `OfficePageSelector` work with `Rotate` and `RotateBy`. Use an ordered batch for several corrections:

```csharp
source.Pages.ApplyAttributes(new[] {
    PdfPageAttributeEdit.RotateBy(90, OfficePageSelector.From(1, 3)),
    PdfPageAttributeEdit.CropMargins(20, 20, 20, 20),
});
source.Save("packet-edited.pdf");
```

Each edit sees the geometry produced by the preceding edits. The batch validates and writes once; a failed or cancelled batch leaves the document unchanged. `ApplyAttributes` accepts a cancellation token for planning, writing, and output readback; requested cancellation throws `OperationCanceledException`.

Rotation and page-box setters use a full rewrite when supported. Files with cross-reference or object streams, and files whose source must be preserved, such as tagged, signed or incrementally updated ones, get an appended revision containing only the changed page dictionaries and cross-reference data. This supports cross-reference streams, object streams, and tagged PDFs while retaining every original byte and the structure tree. The appended cross-reference section follows the final source section's format and links to it through `/Prev`. The operation result exposes the selected route, reasons, and blockers.

`SetPageBox` supports `MediaBox`, `CropBox`, `TrimBox`, `BleedBox`, and `ArtBox`; convenience methods include `SetCropBox` and `SetMediaBox`. Coordinates are in PDF page space. Setting a box leaves source content in the file. `PdfPageAttributeEdit.CropMargins` measures physical points (1/72 inch) from the displayed left, bottom, right, and top edges. It accounts for inherited rotation, page-box origins, and `/UserUnit`. `ResetCrop` restores the current media box. Hidden content remains recoverable. `CropAndTranslate` also changes content and annotation geometry, so it requires a supported full rewrite.

Append-only page attributes retain the bytes covered by earlier approval signatures. Signature trust and later-change policy remain separate validation results. Certification/DocMDP restrictions forbid rotation and page-box changes at every permission level; password permissions and usage rights also apply. Deleting, reordering, inserting, and duplicating pages use their own preservation checks. Page attributes preserve existing tags, but changing page geometry does not by itself establish PDF/A or PDF/UA conformance; validate the saved artifact against the required profile.

Deletion, reordering, and duplication can rebuild cross-reference and object streams through a full rewrite when the remaining document structures can be preserved. A full rewrite writes the form its source has: object streams, only a cross-reference stream, or a classic table. A merge follows the document that supplies the catalog. Sources below PDF 1.5 and sources marked as PDF/A-1 or PDF/X are written with a classic table. The plan reports `Input.CrossReferenceAndObjectStreamsWillBeNormalized`. These operations do not use the page-attribute append-only route.

Tagged page organization uses a catalog-preserving full rewrite. `Delete`, `Reorder`, `Move`, `Duplicate`, `Extract`, and `Split` retain surviving structure elements and update page ownership, parent-tree entries, IDs, fields and navigation. Copies receive separate page objects, structure elements, parent-tree keys and IDs, including across successive copy operations. Marked-content references retain their ownership whether their optional `/Type /MCR` entry is present or omitted. `Reorder` returns mappings for surviving original objects, including annotations used by a host's selection state. The operation plan reports `OrganizePages` and the required structure, form and annotation readback proofs.

`Insert`, `Append` and `Prepend` use `ImportPages` when combining tagged page graphs. The target catalog and metadata remain, imported structure keys and IDs are made distinct across successive imports, and role/class mappings are namespaced. Imported structure roots retain their source language inheritance and explicit language overrides. Incoming form fields, layers, document name trees other than destinations, and unknown structure-root extensions need explicit collision policies and currently fail with a specific error. XFA, ambiguous ownership and unsupported surviving references to deleted pages also fail before an output is adopted. Untagged content cannot be inserted into a declared PDF/UA document without accessible tagging. These operations do not infer a new semantic reading order for structure groups spanning several pages. Import retains the target's metadata and color policy; it does not embed missing fonts or reconcile conformance requirements for arbitrary incoming pages. Validate accessibility and the declared conformance profile on the saved artifact. The broad `ModifyPageTree` gate remains for other writers, including content-changing crop and resize operations.

Use `Pages.NormalizeRotation()` to remove saved quarter-turn rotation while keeping the pages' displayed appearance. Pass `OfficePageSelector.From(1, 3)` to normalize selected pages, or use `NormalizeRotationResult` for the execution plan. Normalization performs a full rewrite of the catalog-rooted graph: it transforms content, boundary boxes, page pattern matrices, annotation appearances, destinations, and page-associated tag layout bounds, then sets each selected page's `/Rotate` to zero. Text and vector content remain editable, and cropped content remains in the file. `/UserUnit`, tagged content, metadata, and standard AcroForm fields are retained. Signed, certified, and usage-rights documents keep their rewrite restrictions. Unsigned signature placeholders are retained, including invisible widgets. Destination coordinates and fit axes follow the transformed default page coordinate system; nullable coordinates and zoom values remain nullable. Visible annotations require readable appearances; unassociated tag layout bounds and shared page annotations produce explicit errors.

PDF page rotation is clockwise. Rendering, search results, interaction regions, and visual-coordinate APIs use the same crop-, rotation-, and `/UserUnit`-aware mapping.

### Production document workflows

Apply one continuous Bates sequence across a batch. Each output includes its page assignments and rewrite-preservation evidence:

```csharp
var inputs = new[] {
    new PdfBatesDocument(File.ReadAllBytes("volume-a.pdf"), "volume-a.pdf"),
    new PdfBatesDocument(File.ReadAllBytes("volume-b.pdf"), "volume-b.pdf")
};

PdfBatesBatchResult numbered = PdfBatesNumberer.Apply(inputs, new PdfBatesNumberingOptions {
    StartNumber = 1200,
    Prefix = "CASE-",
    MinDigits = 6,
    Position = PdfBatesPosition.BottomRight
});

File.WriteAllBytes("volume-a-numbered.pdf", numbered.Documents[0].ToBytes());
Console.WriteLine(numbered.NextNumber);
```

Every label is measured against its target page rectangle. A batch fails instead of wrapping or clipping an identifier that cannot be rendered in full.

Interleave selected pages with explicit output provenance, including reverse order for duplex scan backs:

```csharp
var fronts = new PdfInterleaveSource(File.ReadAllBytes("fronts.pdf"), "fronts");
var backs = new PdfInterleaveSource(File.ReadAllBytes("backs.pdf"), "backs") {
    Reverse = true
};

PdfInterleaveResult interleaved = PdfPageInterleaver.Interleave(
    new[] { fronts, backs },
    new PdfInterleaveOptions { RemainderMode = PdfInterleaveRemainderMode.Reject });

File.WriteAllBytes("duplex-scan.pdf", interleaved.ToBytes());
```

Page-addressed form fields and named links follow the selected pages and their final output ownership; structures that belong only to excluded pages are not carried into the composed document. Tagged sources are rejected by interleaving; use `Merge` to combine complete tagged documents in source order.

Production splitting can combine page-count, text-boundary, and target-size rules. Every part reports its source pages, termination reason, byte size, and whether one indivisible page exceeded the target. Probe count and cumulative generated bytes are bounded and reported for the complete operation:

```csharp
using var records = PdfDocument.Load("records.pdf");
IReadOnlyList<PdfProductionSplitPart> parts = records.Pages.SplitForProduction(
    new PdfProductionSplitOptions {
        MaxPagesPerPart = 100,
        BoundaryText = "START OF RECORD",
        TargetPartSizeBytes = 20L * 1024 * 1024
    });

foreach (PdfProductionSplitPart part in parts) {
    File.WriteAllBytes($"records-{part.PartNumber:000}.pdf", part.ToBytes());
}
```

These operations reuse the existing selector, importer, stamping, mutation preflight, and preservation engines. They do not bypass encryption, permissions, signatures, or catalog-structure policy.

### Stamp and watermark an existing PDF

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument contract = PdfDocument.Load("contract.pdf");
contract.Stamp.Text("Reviewed", new PdfTextStampOptions {
    X = OfficeLength.Points(72),
    Y = OfficeLength.Points(720),
    FontSize = OfficeLength.Points(18),
    Color = OfficeColor.FromRgb(180, 30, 30)
});
contract.Stamp.Watermark(new PdfWatermarkOptions {
    Text = "CONFIDENTIAL",
    FontSize = OfficeLength.Points(54),
    Color = OfficeColor.Gray,
    Rotation = -35
});
contract.Save("contract-reviewed.pdf");
```

An image-backed Stamp annotation keeps the picture in the annotation layer, which can be useful for a handwritten approval mark on an existing page:

```csharp
using System.IO;
using OfficeIMO.Pdf;

using PdfDocument contract = PdfDocument.Load("contract.pdf");
contract.Annotations.AddStamp(
    new PdfStampAnnotationOptions {
        PageNumber = 1,
        X = 72, Y = 700, Width = 144, Height = 48,
        ImageBytes = File.ReadAllBytes("approval.png"),
        Contents = "Reviewed"
    });
contract.Save("contract-marked.pdf");
```

This is a visual annotation, not a cryptographic PDF signature. The encoded image input is limited to 128 MiB by default.

Use `Stamp.Watermark` when you want to reopen and revise a watermark later:

```csharp
using System.Linq;
using OfficeIMO;
using OfficeIMO.Pdf;

var watermark = new PdfWatermarkOptions {
    Text = "DRAFT",
    Rotation = -30,
    Opacity = 0.3,
    Color = OfficeColor.FromRgb(180, 30, 30),
    TargetPages = OfficePageSelector.Parse("1")
};
using (PdfDocument draft = PdfDocument.Load("contract.pdf")) {
    draft.Stamp.Watermark(watermark);
    draft.Save("contract-draft.pdf");
}

var reopened = PdfDocument.Load("contract-draft.pdf");
var revision = reopened.Stamp.ReadWatermarks().Single(mark => mark.Id == watermark.Id);
revision.Text = "APPROVED";
revision.Rotation = 0;
revision.TargetPages = null; // Apply the revised watermark to all pages.
reopened.Stamp.Watermark(revision);
reopened.Save("contract-approved.pdf");
```

Each new `PdfWatermarkOptions` has its own identifier. Reusing that identifier replaces its previous watermark and removes occurrences outside the new page selection. Other watermarks keep their own identifiers. `ReadWatermarks` returns editable settings for watermarks created by this API; it does not infer settings from arbitrary existing text, images, or older `TextWatermark` stamps.

For an image watermark, set `ImageBytes = System.IO.File.ReadAllBytes("logo.png")` instead of text. `Width` and `Height` set its size in points. `X` and `Y` use the visual page's top-left origin; leaving either unset centers that axis. Rotation is clockwise around the watermark's center, and opacity ranges from 0 to 1.

Number the pages of an existing document with `Stamp.PageNumbers`:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

using PdfDocument contract = PdfDocument.Load("contract.pdf");
contract.Stamp.PageNumbers(new PdfPageNumberOptions {
    Text = "Page {n} of {total}",
    Alignment = OfficeAlignment.Right,
    TargetPages = OfficePageSelector.Parse("all,!1") // Leave the cover without a number.
});
contract.Save("contract-numbered.pdf");
```

The wording stays on one line and gets smaller, down to 6 points, when a page is too narrow for it. Set `RenderingOptions` with an embedded font for wording the standard fonts can't write.

Import a complete source page above or below selected target pages without rasterizing it:

```csharp
using PdfDocument contract = PdfDocument.Load("contract.pdf");
contract.Stamp.OverlayPage("letterhead.pdf", new PdfPageOverlayOptions {
    SourcePageNumber = 1,
    TargetPages = OfficePageSelector.Parse("all,!last"),
    Fit = PdfPageOverlayFit.Contain,
    Opacity = 0.9
});
contract.Save("contract-with-letterhead.pdf");
```

For richer existing-page automation, stamp a general visual canvas instead of using separate table-, text-, and image-only operations:

```csharp
using PdfDocument reviewed = PdfDocument.Load("contract.pdf");
reviewed.Stamp.Content((canvas, page) => {
        canvas.Text($"Page {page.PageNumber} of {page.PageCount}", OfficeLength.Points(36), OfficeLength.Points(24), OfficeLength.Points(220), OfficeLength.Points(24))
            .Table(new[] {
                new[] { PdfTableCell.TextCell("Status"), PdfTableCell.TextCell("Reviewed") },
                new[] { PdfTableCell.TextCell("Owner"), PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Legal").Bold() }) }
            }, OfficeLength.Points(36), OfficeLength.Points(620), page.Width - OfficeLength.Points(72), OfficeLength.Points(90));
    }, new PdfCanvasStampOptions {
        TargetPages = OfficePageSelector.Parse("1,last"),
        Opacity = 0.95
    });
reviewed.Save("contract-with-review-panel.pdf");
```

Canvas stamping is intentionally visual-only. Text, rich tables, images, shapes, drawings, clipping, and effects are supported. Interactive links and annotations, named destinations, forms, and document outlines use their dedicated editors so their behavior is not silently flattened or discarded.

Use a scoped canvas blend mode when foreground artwork must composite with the existing page. This example adds a Multiply highlight while keeping dark text legible:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

var highlight = OfficeShape.Rectangle(180, 18);
highlight.FillColor = OfficeColor.FromRgb(255, 230, 70);
highlight.StrokeWidth = 0;

using PdfDocument highlighted = PdfDocument.Load("contract.pdf");
highlighted.Stamp.Content((canvas, page) => canvas
    .BlendMode(OfficeBlendMode.Multiply, blended =>
        blended.Shape(highlight, OfficeLength.Points(72), OfficeLength.Points(140))));
highlighted.Save("contract-highlighted.pdf");
```

`Effect(transform, opacity, blendMode, build)` combines affine transforms, group opacity, and any standard PDF blend mode. Set `BehindContent = true` on `PdfCanvasStampOptions` for a true underlay; use the foreground default when the blend must use existing page artwork as its backdrop.

### Search and edit existing page text

Text editing coordinates use PDF points from the page bottom-left. Inspect a region when the UI needs the existing text and its detected style, then replace or move it through the same text-removal and stamping owners used by redaction and existing-page stamps:

```csharp
PdfDocument document = PdfDocument.Load("contract.pdf");
var region = new PdfPageRegion(pageNumber: 1, x: 72, y: 640, width: 260, height: 28);

PdfRegionText current = document.TextEditor.Inspect(region);
Console.WriteLine($"{current.Text} ({current.SourceFont}, {current.FontSize} pt)");

PdfTextEditResult edited = document.TextEditor.Replace(region, "Approved", new PdfTextEditOptions {
    Color = OfficeColor.FromRgb(25, 110, 55),
    RegionWidthPolicy = PdfTextRegionWidthPolicy.ShrinkToFit,
    MinFontSize = 8
});

document.TextEditor.Add(
    new PdfPageRegion(1, 72, 600, 240, 24),
    "Reviewed by Legal",
    new PdfTextEditOptions { Font = PdfStandardFont.HelveticaBold, FontSize = 11 });
document.Save("contract-edited.pdf");
```

`TextEditor.Find(...)` supports case and whole-word filters over visible, unclipped text. A phrase can continue across consecutive visual lines in the same paragraph, including a line-end hyphen; separate columns and explicit paragraph breaks are not joined. A letter-spaced word, such as `S E C R E T` or letters placed one by one, also matches as the plain word when at least three evenly spaced characters are matched; wider gaps still separate words, detected table cells are not joined, and a spaced number matches only in full. `PdfTextMatch.Text` is the matched text after search normalization, so whitespace may be collapsed and a line-end hyphen may be retained as `-` or omitted. It is not an exact source-text excerpt. `PdfTextMatch.VisualLineBounds` gives one quad per matched visual line for highlighting; `VisualBounds` and `X`/`Y`/`Width`/`Height` remain the combined bounds. `TextEditor.ReplaceAll(...)` preserves unmatched source-span text and keeps wide same-baseline runs such as columns independent. Edits fail closed when an atomic PDF text object would require invisible or clipped text to be recreated without its original rendering state. Region-based add and replace operations preserve the resolved font size by default. Select `RejectOverflow` to reject an over-wide line before mutation, or `ShrinkToFit` to reduce it no lower than `MinimumFontSize`. When `PdfTextEditOptions.Font` is null, safe horizontal runs reuse embedded TrueType fonts and Identity-H CID fonts with readable ToUnicode maps. Replacement text that fits the existing map keeps that font. A missing subset glyph uses the detected standard substitute when its encoding covers the replacement, and adds a warning. Set `Font` explicitly to choose another standard face. Text outside both encodings is rejected before the document changes. Mapped replacement text that requires shaping, bidirectional layout or combining-mark positioning is also rejected by source-font reuse. Other source fonts use the detected standard substitute and report a warning. Clipping, unsupported positioning, shaping and ambiguous ActualText still block edits whose rendering state cannot be recreated safely. `PdfTextEditResult.Warnings` reports source-font substitutions that can change metrics or letterforms.

`PdfReadPage.GetTextSpans()` exposes `PdfTextSpan.TryGetGlyphs(out glyphs)` for immutable encoded character codes, UTF-16 text ranges, baseline origins and advances. One glyph can map to several characters. The method returns false with an empty list when evidence is unavailable or ambiguous, including ActualText replacements. Baseline origins are not exact outlines or clipping bounds.

Set `PdfTextSearchOptions.Sources` to search annotation contents and form field values as well as page text. Each match then says where it was found in `Source`, with the `Annotation` or `FormField` itself, and its bounds are those of the annotation or field. Highlights, underlines and strikeouts also match on the page text they cover. Only page text can be replaced through `TextEditor`.

Use `TextEditor.ReplaceSelected(find, replacement, matchIndexes, searchOptions, editOptions)` to apply a reviewed subset of the zero-based occurrences returned by `TextEditor.Find` with the same query and search options. The document and search contract must remain unchanged between discovery and mutation. `PdfTextMatch.SourceFont`, `FontSize`, and `SuggestedFont` expose the detected style for a review interface.

Invisible OCR text stored with PDF text rendering mode 3 is opt-in for both discovery and mutation. Use `IncludeTextRenderingMode3` to find it, then `AllowTextRenderingMode3` to authorize an edit that preserves the invisible rendering mode:

```csharp
PdfDocument scanned = PdfDocument.Load("scanned-contract.pdf");
var ocrSearch = new PdfTextSearchOptions {
    MatchCase = true,
    IncludeTextRenderingMode3 = true
};

PdfTextMatch ocrMatch = scanned.TextEditor.Find("Account number", ocrSearch).Single();
scanned.TextEditor.Replace(
    ocrMatch,
    "Customer number",
    new PdfTextEditOptions { AllowTextRenderingMode3 = true });

scanned.Save("scanned-contract-corrected.pdf");
```

The OCR opt-ins do not authorize clipping text modes or Type3 font glyph programs, because those glyph programs can paint visible graphics independently of the text rendering mode. One edit also cannot combine visible text and rendering-mode-3 OCR text.

### Find and edit existing page images

Image placement coordinates also use PDF points from the page bottom-left. Discover placements through the editor, then remove, replace, or move one exact invocation without deleting overlapping text, paths, annotations, or unrelated images:

```csharp
PdfDocument document = PdfDocument.Load("contract.pdf");
PdfImagePlacement logo = document.Images.Find(
    new PdfPageRegion(pageNumber: 1, x: 36, y: 720, width: 180, height: 60)).Single();

document.Images.Replace(
    logo,
    File.ReadAllBytes("new-logo.png"),
    new PdfImageEditOptions { Layer = PdfImageEditLayer.AboveExistingContent });

PdfImagePlacement replacement = document.Images.Find(
    new PdfPageRegion(1, 36, 720, 180, 60)).Single();

document.Images.Move(replacement, deltaX: 12, deltaY: -8);
document.Save("contract-with-new-logo.pdf");
```

`Images.Add(...)` fits a new image to a page region. Replacement and movement preserve position, size, and rotation when the source transform is portable; callers explicitly choose whether rewritten content is above or behind existing page content. The editor fails closed for ambiguous placements and for source clipping, opacity, skew/reflection, unresolved transparency, image-mask, raw payload, or inline-image semantics that cannot be reproduced safely. Exact XObject removal remains available for rotated and skewed placements.

`Images.Transform(placement, deltaX, deltaY, scale, options)` translates an image's center and scales both dimensions proportionally while retaining its rotation. The placement must belong to the current document revision. As with movement, the selected `PdfImageEditLayer` controls where the rewritten placement is painted.

### Annotation review threads

Batch annotation edits use `document.Annotations.MoveMany`, `CopyMany`, `RemoveMany`, and `Arrange`. Pass the indirect object numbers from the current `document.Annotations.GetForEditing()` metadata or an authorized inspection snapshot. Each operation expands standard group members and returns one mutation result, with the same encryption, signature, and object-number mapping rules as individual edits. Selections can span pages. `MoveMany` and `CopyMany` use PDF default user-space offsets; `MoveManyVisual` and `CopyManyVisual` use top-left visual offsets and map each page's crop origin, rotation, and user-unit scale independently in the same mutation. `Arrange` accepts `Raise`, `Lower`, `BringToFront`, or `SendToBack` from `PdfAnnotationOrderChange` and preserves the selected annotations' relative order.

`Annotations.GetForEditing()` returns annotation metadata, excluding form widgets, when annotation mutation is permitted by encryption and certification policy. `document.Annotations.GetEditingInteractions(pageNumber)` supplies annotation-only visual hit regions without extracted text, link targets, images, or form fields. Both support annotation editing when copying page content is restricted; `Inspect()` and `Read()` retain their content-extraction permission checks.

`document.Forms.GetForInteraction()` reads field values, options, widget geometry, and whether XFA data is present under content-copy, form-filling, or form-authoring authorization. `document.GetEditingInteractions(pageNumber)` combines permitted annotation and form-widget hit regions without extracting page text or images. These reads do not grant a write operation; use `PlanMutation` to check it. Encrypted form filling still requires owner authorization or an explicit `IgnoreRestrictions` policy for its full-rewrite path.

Authorized form-authoring and hidden-data removal operations check preservation without granting content extraction. Their `PdfRewritePreservationReport` exposes the proof result and issues; `CanReadDetails` indicates whether the complete `Original` and `Rewritten` inspection snapshots may be read. Those properties enforce each input's content-extraction permission.

`document.Annotations.Group(objectNumbers)` groups at least two editable markup annotations on one page using standard `/IRT` and `/RT /Group` relationships. Grouping requires PDF 1.6; older ordinary documents receive a catalog version upgrade. Certified and usage-rights documents that would require that upgrade are rejected because it changes the catalog beyond an annotation edit. `Ungroup(objectNumbers)` removes those relationships from the complete selected groups. `PdfAnnotationGrouping.GetMembers(info.Annotations, objectNumber)` resolves a saved group without including conversational replies. Links, redaction marks, and reply annotations cannot become group members. Locked and read-only annotations are rejected by batch edits. Multi-selection geometry edits move annotations; resize each annotation separately. Free-text callout transforms remain unsupported.

Copies stay on the source pages, retain supported appearances and styles, and receive unique `/NM` names. They preserve the copied groups and linked popups, without copying conversational replies or prior review decisions. Removal retains replies to a removed parent as standalone comments. Append-only removal needs explicit `allowResidualDataInAppendOnly: true` because older revisions retain removed data; it is not a sanitization operation.

Read reply relationships as threads, add a reply, and record a standard review state through the same annotation mutation policy used by lower-level edits:

```csharp
using PdfDocument pdf = PdfDocument.Load("review.pdf");
PdfAnnotationReviewCatalog review = pdf.Annotations.GetReviewCatalog();
int rootObjectNumber = review.Threads[0].Root.Annotation.ObjectNumber!.Value;

pdf.Annotations.AddReply(
    rootObjectNumber,
    "Confirmed against the source record.",
    new PdfAnnotationReplyOptions { Author = "Reviewer", Subject = "Evidence" });

PdfAnnotationReviewCatalog updated = pdf.Annotations.GetReviewCatalog();
int replyObjectNumber = updated.Threads[0].Root.Replies[0].Annotation.ObjectNumber!.Value;
pdf.Annotations.SetReviewState(replyObjectNumber, PdfAnnotationReviewState.Accepted);
pdf.Save("review-accepted.pdf");
```

Replies expose raw `/IRT`, `/RT`, `/State`, `/StateModel`, `/Subj`, and `/IT` metadata alongside the typed standard state. Certified documents use an append-only revision only when the signature permission model allows the annotation change. Thread construction has explicit relationship and nesting limits so hostile reply chains fail closed.

Full annotation rewrites expose `PdfAnnotationEditResult.AnnotationObjectNumberMap` when the writer can report original-to-output object numbers. Use that map to retain an annotation selection after changing its text or geometry; `/NM` names are optional and are not guaranteed to be unique. A null map means no mapping was reported. Append-only edits retain existing object numbers. For page reordering, `document.Pages.Reorder(2, 1)` returns a `PdfPageRewriteResult` with the same mapping contract and a `ToDocument()` method for the rewritten PDF.

Annotation creation and updates accept gray, RGB, or CMYK interior colors, opacity, border width, solid/dashed/beveled/inset/underline styles, and bounded dash patterns. Creation generates supported appearances by default. Updates remove a stale appearance when visual properties change and can explicitly regenerate it with `RegenerateAppearance`.

### Optimize file size

Optimization through `document.Optimization.Apply(...)` is lossless by default. It keeps XMP packets uncompressed and unchanged, preserves embedded XML and its associated-file relationships, and retains output intents and ICC profiles. It preserves an absent Info dictionary for PDF/A-4. `MaximumCompression` uses object and cross-reference streams and rejects PDF/A-1; choose `Balanced`, `Archival` or `Web` for that profile. Filtered XMP inputs are rejected before writing output. Optimize before signing: a signed input is refused because a full rewrite would invalidate its signatures. The compliance fixture gate validates representative PDF/A-2b, PDF/A-3b with PDF/UA-1 invoices, PDF/A-4 and PDF/UA-2 before and after each optimizer profile; conformance claims still require validation of the exact output artifact.

One-bit scans, faxes and masks are stored again in the smallest lossless form: JBIG2, Group 4 or Flate. Every pixel, the polarity, the colour space and the masks stay the same, and an image is replaced only when it gets smaller. JBIG2 pages are written as one region without shared symbols, so no character is ever replaced by a similar one. Images that already use JBIG2 stay as they are. The filter is allowed in PDF/A; PDF/X files get Group 4 or Flate instead. Set `UseJbig2 = false` when the rules of an archive exclude JBIG2. It only stops new JBIG2 images from being written; it doesn't convert existing ones:

```csharp
document.Optimization.Apply(new PdfOptimizationOptions { UseJbig2 = false });
```

#### Compress photos and scans

Set an image quality to compress photos and scans, which loses detail and cannot be undone:

```csharp
using PdfDocument document = PdfDocument.Load("scan.pdf");
document.Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Medium });
document.Save("scan-small.pdf");
```

| Quality | Resolution kept | JPEG quality |
| --- | --- | --- |
| `Original` (default) | unchanged | unchanged |
| `High` | 220 DPI | 85 |
| `Medium` | 150 DPI | 72 |
| `Low` | 110 DPI | 50 |

An image within 10% of that resolution keeps its pixels, because blurring it would save little.

Set `TargetSizeBytes` to fit an upload limit. The lossless result is used when it already fits, unless `ImageQuality` asks for less; otherwise images lose only as much quality as needed, down to 75 DPI. When even that is too large, the smallest result is returned and `TargetSizeReached` is false:

```csharp
PdfOptimizationActionResult result = document.Optimization.Apply(new PdfOptimizationOptions { TargetSizeBytes = 1_000_000 });
Console.WriteLine($"{result.OptimizedLengthBytes} bytes, {result.ImageDpi} DPI, fits: {result.TargetSizeReached}");
```

`Optimization.Estimate(...)` takes the same options and reports the size without changing the document. Up to six images of each kind are compressed for it. When that covers the whole document, `IsExact` is true and the size is the one `Apply` returns; otherwise the result carries an expected size and a range drawn from the sampled images, which images unlike the sample can still exceed. `PdfOptimizationOptions.Progress` reports each compressed image, and the cancellation token stops between images.

Resolution is measured where an image is printed largest, so an image shared by several pages stays sharp on all of them. An image is replaced only when it gets smaller. Text and vector graphics never change, and these images are treated with more care:

- One-bit scans and stencils are only ever stored losslessly, as described above.
- Palette images, and losslessly stored drawings and screenshots with few colours, stay as they are.
- Soft masks only lose resolution, never quality.
- CMYK images stay CMYK. They are stored as CMYK JPEG, with black at full resolution, and are never converted to RGB.
- Images in Lab and DeviceN colour spaces, with a colour-key mask, or blended with their mask in advance stay as they are.
- Images in annotations, patterns, Type 3 fonts and mask groups keep their resolution, because their printed size is not measured. They can still be stored as JPEG. Images written inside page content are not changed.

ICC profiles, tags, alternate text and PDF/A metadata are preserved. `result.Actions` and `result.SkippedActions` give the reason each examined image changed or stayed; when the lossless result is used, only one-bit images are examined. Signed files are refused, as for lossless optimization.

### Verified repair artifacts

Lenient parsing can persist only explicitly recovered structural defects into a normalized artifact. The result must reopen in strict mode and pass the rewrite-preservation comparison:

```csharp
using PdfDocument damaged = PdfDocument.Load("recovered-input.pdf");
PdfRepairArtifactResult repaired = PdfRepairArtifact.Create(damaged);

if (repaired.IsVerified) {
    File.WriteAllBytes("repaired.pdf", repaired.ToBytes());
}
```

Detected-only ambiguity is rejected by default. Encrypted PDFs, signatures, certification permissions, and usage rights are not silently removed by the repair workflow.

## Forms

```csharp
using OfficeIMO.Pdf;

using PdfDocument form = PdfDocument.Load("application-form.pdf");
form.Forms.Fill(new Dictionary<string, string> {
    ["Applicant.Name"] = "Adele Vance",
    ["Applicant.Email"] = "adele@example.com",
    ["Approval.Status"] = "Approved"
}, new PdfFormFillerOptions { Flatten = true });
form.Save("application-form-filled.pdf");
```

`Forms.Fill` keeps the fields editable; set `PdfFormFillerOptions.Flatten` to make the values part of the page instead. Both change the loaded document. Pass a cancellation token as the third argument to cancel a job. Text and choice appearances share the same placement rules for new fields, filled copies and appended revisions; flattening also retains inherited left, center or right alignment when a source field has no saved appearance.

### Add fields to a new document

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument.Create()
    .Compose(layout => layout.Content(content => content
        .Paragraph("Name")
        .TextField("Applicant.Name")
        .Row(row => row
            .RelativeColumn(column => column.SignatureField("Applicant.Signature").Paragraph("Signature"))
            .RelativeColumn(column => column.TextField("Applicant.Date", width: OfficeLength.Points(90)).Paragraph("Date")))))
    .Save("application-form.pdf");
```

Text, choice and signature fields without a `width` fill the row column, text column or narrower panel (one with a `MaxWidth`) they are in, and text and choice fields fill their table cell. Placed directly on the page they are 180 points wide, or as wide as the page content when that is less.

`SignatureField` adds an empty field that a person signs in a PDF viewer. To sign it from code, pass its name as `PdfExternalSignatureOptions.FieldName`; a visible appearance then takes the page, position and size of the field. Signing applies the field's lock, checks its seed values and refuses a field that is already signed or that asks for something the signature does not provide. A name that the document does not have yet adds a new field.

### Form data files and filling from many records

`Forms.ExportFdf` and `Forms.ImportFdf` exchange values as FDF, and `Forms.ExportXfdf` and `Forms.ImportXfdf` as XFDF. A value for a field the form does not have is rejected. Set `PdfFormFillerOptions.SkipUnknownFields` to leave it out instead, and `ReadOnlyFields` to skip or reject values for read-only fields, which are filled by default. `ReportDiagnosticsTo` lists every skipped field.

`Forms.FillRecords` fills one copy of the form for each record, and `Forms.MergeRecords` combines the copies into one document:

```csharp
using OfficeIMO.Pdf;

using PdfDocument template = PdfDocument.Load("badge.pdf");
var records = new[] {
    new PdfFormDataSet(new Dictionary<string, string> { ["Name"] = "Adele Vance", ["Team"] = "Design" }),
    new PdfFormDataSet(new Dictionary<string, string> { ["Name"] = "Alex Wilber", ["Team"] = "Sales" })
};
var options = new PdfFormFillerOptions { Flatten = true };

foreach (PdfFormRecordResult result in template.Forms.FillRecords(records, options)) {
    using PdfDocument? badge = result.Document;
    if (badge is null) Console.WriteLine($"Record {result.RecordIndex}: {result.Error!.Message}");
    else badge.Save($"badge-{result.RecordIndex}.pdf");
}

using PdfDocument all = template.Forms.MergeRecords(records, options);
all.Save("badges.pdf");
```

`FillRecords` makes each copy when the loop asks for it, so memory use does not grow with the number of records. A record that cannot be used is reported in its result, and `Diagnostics` names skipped values and required fields that stay empty. `MergeRecords` holds the filled copies until they are combined, up to `PdfLoadOptions.MaxInputBytes`, and stops at the first failed record unless you pass a callback for the results. Without flattening, fields in the second and later copies get new names, because one document cannot hold two values for the same field.

### Fill and flatten a PDF form

The [equipment inspection example](../Sources/OfficeIMO.Examples/Showcase/Workflows/EquipmentInspection.cs) saves a blank template, a completed editable copy and a permanent record.

`Forms.FillResult` chooses the revision itself. When a full rewrite would break a signature, it appends the values as a new revision after the original bytes. This covers certified forms whose DocMDP level allows fill-in, and Reader-extended forms such as IRS and other government forms whose only signature is a usage-rights (`/UR3`) signature granting `/Form /FillIn`. Other changes to those forms stay blocked. Existing JavaScript and other actions are kept unchanged, and the plan reports `Input.ActiveContentPreserved`. On a hybrid AcroForm/XFA form the revision fills the AcroForm fields and reports `Input.XfaDataNotSynchronized`, because XFA-aware viewers such as Adobe Acrobat may keep showing the unchanged XFA data. Set `XfaHandling` to remove the XFA packet in the appended revision so XFA-aware viewers can use the AcroForm values. Removal can invalidate Adobe Reader usage rights; preserving the original signed bytes does not establish viewer acceptance of the changed form. Certified forms retain their XFA packet: removing it changes the form definition and is refused under DocMDP.

```csharp
using OfficeIMO.Pdf;

PdfDocument form = PdfDocument.Load("fw9.pdf");
var values = new Dictionary<string, PdfFormFieldValue> {
    ["topmostSubform[0].Page1[0].f1_01[0]"] = PdfFormFieldValue.From("Adele Vance")
};
PdfMutationPlan plan = form.PlanMutation(PdfMutationOperation.FillFormFields, values.Keys);
Console.WriteLine($"{plan.ExecutionMode}: {string.Join(", ", plan.Warnings)}");

form.Forms.AppendRevision(values, new PdfIncrementalFormFieldUpdateOptions {
    GenerateAppearanceStreams = true,
    KeepNeedAppearances = false,
    XfaHandling = PdfFormXfaHandling.Remove
});
form.Save("fw9-filled.pdf");
```

For an interactive editor, `PdfFormFieldValueAssessment.Assess(field, value)` checks the proposed value against declared field metadata before applying it. It reports read-only fields, scalar/multiple-value conflicts, text length, radio clearing, and non-editable choices, including ambiguous display labels. It also assesses a bounded inert numeric helper profile from field/widget actions: separator notation, review precision and literal range. Unsupported or extra script code produces an error. This policy requires a corrected value rather than simulating Acrobat formatting. `PdfFormField.Actions` exposes actions on separate field dictionaries; widget actions remain on `PdfFormWidget.Actions`. Empty required fields produce warnings so an unfinished form can still be saved. Text limits count Unicode scalar values. Assessment does not run JavaScript or replace document permissions, appearance generation, or validation of the saved result; Unicode appearances still need suitable fonts.

To make both readable form fields and supported visual annotations static in one artifact, use the combined operation and retain its separate affected counts:

```csharp
using PdfDocument reviewed = PdfDocument.Load("application-reviewed.pdf");
PdfInteractiveContentFlattenResult flattened = reviewed.FlattenInteractiveContent();

Console.WriteLine($"Fields: {flattened.FlattenedFormFieldCount}");
Console.WriteLine($"Annotations: {flattened.FlattenedAnnotationCount}");
reviewed.Save("application-static.pdf");
```

### Add interactive fields to an existing PDF

```csharp
using PdfDocument input = PdfDocument.Load("input.pdf");
PdfAcroFormEditResult edited = input.Forms.Edit(form => form
    .Create(new PdfFormFieldCreateOptions {
        Name = "customer.notes",
        Kind = PdfFormFieldCreationKind.Text,
        PageNumber = 1,
        X = 72,
        Y = 560,
        Width = 240,
        Height = 60,
        Style = new PdfFormFieldStyle { IsMultiline = true }
    })
    .Create(new PdfFormFieldCreateOptions {
        Name = "calculate",
        Kind = PdfFormFieldCreationKind.PushButton,
        PageNumber = 1,
        X = 72,
        Y = 520,
        Width = 100,
        Height = 24,
        Caption = "Calculate",
        JavaScript = "this.getField('total').value = 42;"
    }));

input.Save("form.pdf");
```

For a static paper-style form, inspect proposed fields before creating any widgets:

```csharp
PdfDocument source = PdfDocument.Load("static-form.pdf");
PdfStaticFormRecognitionReport proposals = source.Forms.RecognizeStaticLayout();
foreach (PdfStaticFormFieldProposal field in proposals.Proposals)
    Console.WriteLine($"{field.Index}: {field.Label} ({field.Kind}, {field.Confidence:0.00})");

int[] accepted = proposals.Proposals
    .Where(field => field.Confidence >= 0.6)
    .Select(field => field.Index)
    .ToArray();
if (accepted.Length > 0)
    File.WriteAllBytes("fillable-form.pdf", proposals.ApplySelected(accepted).ToBytes());
```

Recognition proposes text fields from empty continuous outlines or writing lines and check boxes from small square outlines. Dashed outlines and writing lines are skipped with an `unsupported-outline-dash` diagnostic because their painted segments cannot be proven from the recognition geometry. Later fill, stroke, or image paint that intersects a required outline segment is also skipped conservatively, including partially erased boxes and writing lines. Exact rectangular path fills can prove opaque covers; arbitrary or compound paths do not prove their entire bounds are filled. Compound filled-and-stroked paths are not split into independent field candidates, since their shared fill rule can leave holes. Nearby native text supplies labels; callers can also pass bounded positioned OCR text as `PdfStaticFormTextEvidence` without installing an OCR runtime in `OfficeIMO.Pdf`. Native labels require perceptible opacity, resolved paint, proven contrast, and full visibility within the visual page and any rectangular clip. Patterned, dashed-stroke, or combined fill-and-stroke labels, labels with partial or unproven clipping, and image backdrops need separate visibility evidence such as positioned OCR. Native text crossing a page or crop edge still counts as possible field occupancy within the visible page. Labels partially covered by later paint are excluded. A label names at most one nearest eligible field; equally plausible assignments require manual authoring. Detected table text and table regions are excluded from automatic form evidence. Duplicate labels retain the strongest evidence after the OCR confidence adjustment, and native text occupancy respects exact rectangular clips and conservative text-stroke envelopes. Overlapping labels that support different fields require manual assignment. Unsupported graphics-state paint is excluded from field evidence. The report includes page-local tab order suggestions and collision diagnostics. It does not infer radio groups, choice values, calculations, or form actions from static marks. Applying selected proposals edits the analyzed PDF snapshot; a new analysis is needed to include later changes to the source document. The usual PDF mutation and preservation checks apply.

The same transaction creates text fields, check boxes, combo or list choices, radio-button groups, push buttons, and empty signature fields. Generated widget appearances use `PdfFormFieldStyle`; widget JavaScript is returned as inert, typed `PdfFormWidgetAction` data and is never executed by OfficeIMO.Pdf. Form edits and fills preserve eligible actions owned by form widgets. Unrelated catalog, page, outline, or annotation active content remains a rewrite blocker. Flattening removes actions owned by the fields being flattened, while hidden-data removal drops active content without discarding the remaining form tree.

## Security and signatures

<!-- powerforge:code source="Build/DocumentationExamples/Pdf/Program.cs" region="Protect" -->
```csharp
PdfSecurityMutationResult protectedPdf = PdfDocument.Load("Service-review.pdf")
    .Security.Encrypt(new PdfStandardEncryptionOptions("open-password") {
        OwnerPassword = "owner-password"
    });
File.WriteAllBytes("Service-review-protected.pdf", protectedPdf.Pdf);
```
<!-- /powerforge:code -->

`Security.Encrypt` applies Standard security, AES-256 by default, with typed permissions and Unicode passwords; read `PdfSecurityMutationResult.Pdf` for the protected bytes and `PreservationReport` for what the rewrite kept. `Security.Decrypt(ownerPassword)` removes protection. To protect a new document as it is written, pass `new PdfCreateOptions().SetEncryption("open-password", ownerPassword: "owner-password")` to `PdfDocument.Create`.

### Opening password-protected PDFs

`Load` throws `OfficePasswordException` when the password is missing or wrong, so ask for it there. To look at a file without its password, use `OfficeDocument.Inspect` from the `OfficeIMO` package. It opens what it can and does not throw for a locked file:

```csharp
OfficeDocumentInfo info = OfficeDocument.Inspect("incoming.pdf", new OfficeInspectOptions { IncludeSummary = true, IncludeContent = false });
if (info.IsEncrypted == true && info.PdfPreflight?.CanRead == false) {
    Console.WriteLine("This PDF needs a password.");
}
```

`PdfLoadOptions.Password` opens Standard security revisions 2 to 7: RC4, AES-128, AES-256 and the AES-256-GCM crypt filter of ISO/TS 32003 (`/AESV4`, revision 7). Revision 5 and later passwords pass through SASLprep (RFC 4013) before UTF-8 encoding, as ISO 32000-2 requires, so a password typed with a feminine ordinal (U+00AA) and a soft hyphen (U+00AD), `"S\u00AASL\u00ADprep"`, matches `"SaSLprep"`. OfficeIMO writes passwords the same way; a password that SASLprep prohibits, such as one with control characters, keeps its plain NFKC form, and files whose producer skipped SASLprep still open.

AES-GCM checks every string's and stream's authentication tag before using it and throws `PdfEncryptedContentIntegrityException` when encrypted content was changed. .NET 8 and later use the platform `AesGcm`; .NET Framework, .NET Standard 2.0 hosts, browser WebAssembly and callers that set `AesCryptographyProvider` use a managed GCM over the AES block cipher. The document-level MAC of ISO/TS 32004 (`/KDFSalt`, `/AuthCode`) is not verified, and appending incremental updates to revision 7 files is refused. OfficeIMO does not write revision 7: AES-256 revision 6 remains the output default because most PDF readers cannot open AES-GCM files yet.

A file that encrypts only its embedded files (`/StmF` and `/StrF /Identity` with an `/EFF` crypt filter) opens without a password; extracting its attachments throws `OfficePasswordException` until the document is opened with the password. Streams that name a crypt filter through `/Filter /Crypt` are decrypted with that filter, including `/Identity`. RC4 files without `/Length` use the 40-bit default and, for `/V 2` and `/V 3`, also accept the 128-bit key some producers wrote; a damaged `/O` or `/U` entry or an `/Encrypt` reference that cannot be resolved throws `PdfUnsupportedEncryptionException`.

### Password protection on browser or restricted hosts

Desktop and server applications use platform AES automatically. A host without synchronous platform AES can pass the managed provider included in `OfficeIMO.Core` explicitly; the same provider handles writing and opening the protected PDF.

```csharp
using OfficeIMO.Pdf;
using OfficeIMO.Security;

IOfficeAesCryptographyProvider aes = OfficeManagedAesCryptographyProvider.Default;
var encryption = new PdfStandardEncryptionOptions("reader-password") {
    OwnerPassword = "owner-password",
    Algorithm = PdfStandardEncryptionAlgorithm.Aes256,
    AesCryptographyProvider = aes
};

PdfDocument.Create(pdf => pdf.Content(content => content
        .Paragraph(p => p.AddText("Protected in the current host."))),
        new PdfCreateOptions().Encryption(encryption))
    .Save("protected.pdf");

PdfDocument opened = PdfDocument.Load("protected.pdf", new PdfLoadOptions {
    Password = "owner-password",
    AesCryptographyProvider = aes
});
```

Supported page, text, form, metadata and redaction rewrites retain the authenticated source's passwords, permissions and Standard-security settings. Extraction and splitting retain that protection too. Merge output uses the primary source's settings; an unencrypted primary produces an unencrypted output, and the merge report records the decision. Use `Security.Decrypt(ownerPassword)` when the output must be unencrypted. Unsupported encryption dictionaries and signed full rewrites remain blocked.

### Certificate-encrypted PDFs

PDFs encrypted for certificate recipients (the public-key security handler, `/Filter /Adobe.PubSec`) open when you pass a recipient certificate with its private key. `OfficeIMO.Security` decrypts the recipient's CMS envelope; `OfficeIMO.Pdf` derives the file key from it.

```csharp
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Pdf;
using OfficeIMO.Security;

// .NET 9 and later. On .NET 8 and .NET Framework use new X509Certificate2("recipient.pfx", "pfx-password").
using X509Certificate2 recipient = X509CertificateLoader.LoadPkcs12FromFile("recipient.pfx", "pfx-password");
PdfDocument document = PdfDocument.Load("certificate-encrypted.pdf", new PdfLoadOptions {
    PublicKeyDecryption = new PdfPublicKeyDecryptionOptions(OfficeSecurityProvider.Default, recipient)
});
string text = document.Read().Text;
```

Reading supports `/SubFilter` `adbe.pkcs7.s3` and `adbe.pkcs7.s4` (RC4, `/V` 1 and 2) and `adbe.pkcs7.s5` with a crypt filter (`/V 4` with RC4 or AESV2, `/V 5` with AESV3), including `/EncryptMetadata false`. Several certificates can be passed; each is tried against every recipient entry. The matched recipient's permission bits become `PdfDocumentSecurityInfo.EncryptionPermissions` and are enforced like user-password permissions, with `PasswordAuthenticationRole` set to `PublicKeyRecipient`. A recipient never has owner authorization, so removing or replacing the encryption is refused.

A missing or unusable certificate throws `OfficePasswordException`, and its `Reason` says why: `CertificateRequired` when no `PublicKeyDecryption` was supplied, `CertificateNotRecipient` when no certificate matches a recipient, and `CertificateRejected` when a matching entry cannot be decrypted (for example, the certificate has no private key). Encryption the reader cannot handle throws `PdfUnsupportedEncryptionException` for other sub-filters, `/V` and crypt-method combinations, different crypt filters for streams and strings or for embedded files, crypt filter and document `/Length` values that disagree, AES-GCM (`/V 6`), or recipient data that is not a 20-byte seed plus 4 permission bytes.

To encrypt a PDF for recipients, pass their certificates; only the public keys are needed. Every recipient gets the same permissions, and the file is written as `adbe.pkcs7.s5` with an AES-256 (`AESV3`) crypt filter.

```csharp
using X509Certificate2 alice = X509CertificateLoader.LoadCertificateFromFile("alice.cer");
using X509Certificate2 bob = X509CertificateLoader.LoadCertificateFromFile("bob.cer");
PdfSecurityMutationResult encrypted = PdfDocument.Load("report.pdf").Security.EncryptForRecipients(
    new PdfPublicKeyEncryptionOptions(OfficeSecurityProvider.Default, new[] { alice, bob }) {
        AllowedPermissions = PdfStandardPermissions.All & ~PdfStandardPermissions.ModifyContents
    });
File.WriteAllBytes("report-for-recipients.pdf", encrypted.Pdf);
```

`OfficeIMO.Security` builds one CMS EnvelopedData for all recipients; it supports RSA recipient certificates (key transport). The rewrite is checked by reopening it with the seed OfficeIMO generated, so no private key is needed to encrypt. Rewriting a recipient-opened PDF while keeping its recipients is not supported yet.

### Viewing protected PDFs

A user password can allow viewing while restricting extraction. Use the viewing contract to obtain page geometry and render a page for display:

```csharp
PdfDocument protectedDocument = PdfDocument.Load("protected.pdf", new PdfLoadOptions {
    Password = "document-open-password"
});
PdfDocumentViewInfo view = protectedDocument.InspectForViewing();
PdfImageExportOptions display = PdfImageExportOptions.ForDisplay();
display.PageSelector = OfficePageSelector.Parse("1");
display.Scale = 1.5;
display.MaxRasterPixels = 4_000_000;
display.MaxOutputBytesPerPage = 16 * 1024 * 1024;
PdfPageRenderResult page = protectedDocument.Render.Pages(display)[0];
// Pass page.Bytes (PNG) to the host's image control.
```

`InspectForViewing` returns page geometry, security and the `CanExtractText` and `CanExtractContent` permissions without decoding page content. When `CanExtractContent` is true, call `Inspect()` for catalog facts or `Read()` for content. The display path returns flattened pixels and rendering diagnostics without exposing editable drawing objects, source images, fonts, or a logical text model. It still requires a valid password and observes parsing, pixel, output-size, timeout, and cancellation limits. `Inspect`, `Read`, drawing/image export, page extraction, printing, and mutation retain their respective permission checks. Display pixels are not a DRM boundary: hosts must keep their copy, export, and print actions tied to the authenticated permissions.

### Certificate-based PDF signatures

PDF signature discovery, byte-range inspection, mutation blocking, and caller-defined external signing do not require `OfficeIMO.Security`. For the built-in CMS adapter, install the optional package and pass its provider explicitly:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Security;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
using var signer = new PdfCmsExternalSigner(security, signingCertificate);

using PdfDocument contract = PdfDocument.Load("contract.pdf");
PdfExternalSignatureCompletion signed = contract.Security.SignExternal(
        signer,
        new PdfExternalSignatureOptions {
            FieldName = "Approval",
            VisibleAppearance = new PdfVisibleSignatureAppearanceOptions {
                ImageBytes = File.ReadAllBytes("approval-mark.png"),
                ImageFit = OfficeImageFit.Contain,
                ShowText = false,
                ShowBackground = false,
                ShowBorder = false
            }
        });

var cryptography = new PdfCmsSignatureCryptographyProvider(
    security,
    new CmsVerificationOptions());
PdfSignatureValidationReport report = contract.Security.ValidateSignatures(cryptography);
```

Set `SubFilter = PdfExternalSignatureSubFilter.CadesDetached` in the signature options for PAdES B-B. The built-in signer emits signing-certificate-v2 and omits CMS signing-time for that subfilter. Both RSA and ECDSA certificates are supported. For B-T, set `CmsSigningOptions.SignatureTimestampProvider` to an RFC 3161 token provider, such as `Rfc3161TimestampClient.GetTimestamp`; its transport and trust policy belong to the caller. Document timestamps use a separate RFC 3161 signer.

Text appearances require an explicit `PdfVisibleSignatureAppearanceOptions.Font` containing an embedded TrueType font. Image-only appearances do not require it. Long text wraps, then gets smaller to fit; set `TextBesideImage` to keep the image on the left and the text on the right. On a rotated page the appearance reads upright, as the page is displayed.

#### Long-term validation, revocation and PAdES levels

`pdf.Security.FetchAndEnrichLongTermValidationAsync` turns a B-T signature into B-LT. It builds the signer and signature time-stamp authority paths, fetches an OCSP response (or a CRL when no responder answers) for every issued certificate, and appends the responses and path certificates to the document as a DSS/VRI revision. Adding a document time-stamp afterwards gives B-LTA.

```csharp
using OfficeIMO.Pdf;
using OfficeIMO.Security;

var cryptography = new PdfCmsSignatureCryptographyProvider(OfficeSecurityProvider.Default, new CmsVerificationOptions());
using var fetcher = new CertificateRevocationFetcher();

using PdfDocument pdf = PdfDocument.Load(signedPdf);
int signature = pdf.Security.ValidateSignatures(cryptography).Signatures[0].Signature.ObjectNumber;
PdfLongTermValidationEnrichmentResult longTerm =
    await pdf.Security.FetchAndEnrichLongTermValidationAsync(signature, cryptography, fetcher);
pdf.Save("signed-lt.pdf");

foreach (PdfSignatureValidationResult result in longTerm.ValidationAfter.Signatures) {
    Console.WriteLine($"{result.Signature.FieldName}: {result.PadesLevel}, revocation {result.CryptographicResult?.RevocationStatus}");
}
```

`CertificateRevocationFetcher` uses only http and https locations from the certificates' authority information access and CRL distribution points, limits each exchange to `Timeout` (15 seconds) and `MaxResponseBytes` (32 MiB), and caches each response until its `nextUpdate`. Those locations come from the document being processed, so loopback, private, link-local and other non-public addresses are refused unless `AllowPrivateNetworkAddresses` is set for an internal PKI. While they are refused, connections go directly to the server without a proxy. On .NET 8 and later every resolved address is checked when the connection is made; older frameworks check the resolved addresses before each request, send http requests to the checked address and rely on certificate validation to bind https connections to the host name. Fetch problems are listed in `FetchFindings`. Any `ICertificateRevocationFetcher` can replace it, and `EnrichLongTermValidation` and `EnrichLongTermValidationAsync` accept caller-supplied evidence.

Validation reads revocation data from the document. `PdfCmsSignatureCryptographyProvider.RevocationPolicy` chooses the source:

| Policy | Revocation data used |
| --- | --- |
| `EmbeddedOnly` (default) | DSS/VRI values and revocation data inside the CMS signature (CMS `crls` and the Adobe revocation-information archival attribute). Never contacts the network. |
| `EmbeddedThenOnline` | Embedded data first; certificates it does not settle are fetched through `RevocationFetcher`. |
| `Online` | Freshly fetched data only, through `RevocationFetcher`. |

The signer path is checked at the time of the earliest valid signature time-stamp, so a certificate that expired or was revoked after that time-stamp does not invalidate the signature; revocation before the time-stamp does, even when it happened after signing. Time-stamp authority paths are checked at their generation time. An OCSP response or CRL counts when its signature verifies against the issuer or a delegated OCSP responder, its validity window covers the checked time or it was issued later, and its signer was valid when it was produced. When the OCSP responder or CRL issuer certificate has since expired, the data still counts if a valid document time-stamp covers the revision that holds it. Revocation is reported per certificate as findings; `RevocationStatus` is `Invalid` when a certificate was revoked before the checked time and `Indeterminate`, with the reason, when no usable data exists. Revoked signatures clear `CryptographicTrustVerified`.

`PdfSignatureValidationResult.PadesLevel` reports the PAdES baseline level that validation established:

| Level | Requires |
| --- | --- |
| `BaselineB` | `ETSI.CAdES.detached`, valid signature math and digest, ESS signing-certificate-v2 |
| `BaselineT` | B-B plus a valid signature time-stamp or a valid later document time-stamp |
| `BaselineLT` | B-T plus valid revocation status for every signer and time-stamp authority certificate, settled by DSS data |
| `BaselineLTA` | B-LT plus a valid document time-stamp covering the DSS data used |

When a level is not reached, the signature's findings include `pades-baseline-b-not-reached`, `pades-baseline-t-not-reached`, `pades-baseline-lt-not-reached` or `pades-baseline-lta-not-reached` with the reason. Trust anchors come from `CmsVerificationOptions.CertificateValidation`; EU trusted lists are not consulted.

The PDF package owns byte ranges, incremental updates, signature dictionaries, and preservation policy. The optional provider owns CMS, timestamps, and certificate trust. A custom `IPdfExternalSigner` or `IPdfSignatureCryptographyProvider` remains valid without `OfficeIMO.Security`. Authenticated encrypted signing appends a revision while retaining the original bytes and encryption. Signature metadata and visible appearances are encrypted; the detached CMS `/Contents` remains unencrypted as required by the PDF format. The optional appearance image is visual content only; certificate validation remains the source of signer identity. Set `ShowText`, `ShowBackground`, and `ShowBorder` to `false` for an image-only appearance. Existing appearances retain their background and border because both new visibility options default to `true`.

## Redaction

```csharp
PdfDocument source = PdfDocument.Load("contract.pdf");
PdfRedactionPlan plan = source.Redactions.Search(
    new PdfRedactionSearchOptions().AddLiteral("Account: 123-45-6789"));

// Present plan.Areas and plan.Matches for approval before applying it.
var verification = new PdfRedactionVerificationOptions {
    RequireCompleteStreamInspection = true,
    CheckManagedRendering = true
}.RequireRemovedText("Account: 123-45-6789");

PdfRedactionApplyResult redacted = source.Redactions.Apply(
    plan,
    verificationOptions: verification);

redacted.ThrowIfUnverified();
File.WriteAllBytes("contract-redacted.pdf", redacted.Pdf);
Console.WriteLine(redacted.Evidence.Summary);
```

Build a source-bound plan, review its areas and matches, then apply that exact plan and retain the evidence report with the output: `Evidence.Items` records a verified-absent, residual, or inconclusive outcome for every reviewed match. The report also exposes source/output hashes, residual matches, verification details, and affected page numbers. A UI can pass those page numbers to the existing page renderer for before/after previews without making rendering part of the redaction contract.

### Review, apply, and verify redactions

Redaction search, matching, and verification include artifact text, including painted headers and footers, regardless of `PdfLoadOptions.IncludeArtifactText`. Ordinary reading still omits artifacts by default. Page limits also apply to artifact text. Unsupported glyph mappings produce a blocked plan rather than verified removal. Removing content also clears `ActualText` and `Alt` from the marked-content section around it, and a search is blocked while its term remains in a comment or after `%%EOF`.

`MatchCase` applies to every copy a search reaches, including alternate text, annotations, form values and metadata, so a copy in different case stays when `MatchCase` is true.

Search also includes live bookmark titles. A matching title is cleared in full, including when it is the only match; the item, its children, sibling links, counts, and destinations remain. Literal, escaped, hex, UTF-16 and PDFDocEncoding titles use the same search criteria and saved-output residue checks. Bookmark titles are document-level data, so page limits do not exclude matching titles. This cleanup runs regardless of `CleanupScope`. Plans and evidence list each removal as `BookmarkTitle`, with no title value in `Text`.

Redaction preserves local destination arrays, `/GoTo` actions and standard `/Named` navigation (`NextPage`, `PrevPage`, `FirstPage`, `LastPage`), including safe `/Next` chains and additional actions. The same action proof covers bookmarks, opening actions and link annotations; other named commands remain refused. A matching named-destination identifier or outline `/Dest` string blocks the plan because renaming it could break navigation bindings. URI opening and outline actions, and every other unsupported navigation action type, remain refused. Removing tagged annotations also repairs their OBJR kids and ParentTree entries and detaches reply relationships to removed annotations. Unexplained references still block the rewrite. Existing URI link-annotation handling remains available; its destination strings use the annotation search and residue checks. Presentation navigation (`/PresSteps`, `/NA`, `/PA`) remains refused. These navigation permissions apply only to Redact; other mutation operations keep their existing rules. If post-save search verification exhausts its bounded work budget, application throws `PdfMutationBlockedException` with `FullRewrite.ProofFailed.RedactionResidue`; it returns no verified output.

Use `PdfRedactionSearchOptions.PageSelector` to restrict candidate discovery to selected pages, for example `OfficePageSelector.Parse("2-4")`. Null searches all pages. By default, search marks complete matching logical text blocks, so present the resulting areas for review rather than assuming that only the matched substring will be removed. Literal text, regular expressions and entity searches also find letter-spaced words, under the same rules as `TextEditor.Find(...)`, and mark the matched word itself. A regular expression runs on the text as written and again with those words joined.

Set `TextSelection` to `MatchedGlyphs` to select only the encoded glyphs belonging to literal or regular-expression occurrences. This uses the same native text flows, wrapped-line matching, and table boundaries as located text search. `ContentScope` controls the generated areas independently; choose `TextOnly` to preserve artwork and images beneath the selected text:

```csharp
var search = new PdfRedactionSearchOptions {
    TextSelection = PdfRedactionTextSelection.MatchedGlyphs,
    ContentScope = PdfRedactionContentScope.TextOnly
}.AddLiteral("Account: 123-45-6789");
using PdfDocument draft = PdfDocument.Load("contract.pdf");
PdfRedactionPlan precise = draft.Redactions.Search(search);
// Present precise.Areas and any blocking precise.Findings before applying it.
PdfRedactionApplyResult result = draft.Redactions.Apply(precise);
result.ThrowIfUnverified();
```

Touching native text fragments from the same match and baseline share one reviewed rectangle. Wrapped lines and separated fragments remain separate areas. When editing a review reason, use `area.WithLabel(reason)` to retain its exact geometry and precise removal policy; constructing a new rectangle from its bounds loses that evidence. After checking the search plan's `IsReviewable` and `Findings`, pass the selected, relabeled areas to `source.Redactions.Plan(...)` for a fresh impact review.

Matched-glyph selection removes exactly the selected glyphs, identified by page position and encoded bytes, and paints the full mark over them. The mark can reach into a neighbouring line: on single-spaced text it clips the descender tips of the line above, and that line stays in the file and remains extractable. A search mark cannot be saved as a `/Redact` annotation, because an annotation records only a rectangle.

Both selection modes also cover copies the page text doesn't show. Occurrences in hidden layers are removed without a mark and without touching what overlaps them (whole-block search takes the hidden line that holds the match). Tagged `Alt`, `ActualText`, `E` and `TU` entries holding the searched text are removed, in property lists and inline marked content alike, and the output is refused if those entries or a Form XObject that no page paints still hold it. A section that loses content loses its alternate text, however it is stored and whichever content stream closes it. When the same value also describes retained content, through a shared property list, a repeated section, a form painted twice or a structure element, it leaves those holders too: a private copy would keep the text in the file, so retained sections keep their marks without the description. A page-scoped search leaves a shared list and structure elements with the pages it did not cover and edits its own page's copy.

A search mark keeps its full height, but only image pixels follow that rectangle. Vector paths and annotations are removed when they overlap the matched glyphs, so a table rule or link on the next line stays. Annotations holding the searched text in their contents or appearance go on every searched page, even one with no text match, and appear in the plan as annotation matches. Such a page paints no mark.

Search also covers form fields, whether or not `/Fields` lists the widget. A field holding the searched text in `/V`, `/DV`, `/RV`, `/TU`, `/TM`, widget `/Contents`, a caption or its appearance has the whole value cleared, because cutting a word out can't be proven safe against formats, comb layouts and scripts. The field and its widgets stay, appearances keep their border and background, choice options holding the text are dropped and selections renumbered, and a button state holding it is renamed with the button set to off. Each field appears in the plan as a `FormField` match carrying its name, never its value. A field has one value, so one reaching a searched page is cleared on every page; a field with no widget on a searched page stays. XFA data holding the text is removed from hybrid forms, and a form that depends on XFA is refused. Output still holding a searched value is refused. Field names themselves are not changed: a field name containing searched text blocks the plan. JavaScript actions, field `/AA` and document `/Names` JavaScript retain the active-content refusal. Matching XMP is detached from every live owner, including structure elements, nested dictionaries and stream dictionaries sharing one metadata stream. Nonmatching metadata stays. Data exclusively owned by excluded pages stays. Matching `/Info` is also removed regardless of `CleanupScope`; the plan discloses metadata cleanup. A final check of saved string objects and decoded text-bearing streams refuses unexpected residue; PDF names and dictionary keys are excluded. A search with no live match is blocked if an earlier revision still holds searched text. Search labels and evidence omit matched values; `FormField` matches retain the field name. Signed files are not rewritten: use an unsigned derivative workflow and re-sign the result. Unpainted forms holding the searched text are removed too.

Unsigned, unencrypted PDFs with object streams or cross-reference streams normalize to a single-revision file of the same form when the winning entries across the complete xref chain agree with the reader's live objects. This includes hybrid, linearized and incremental PDFs. Tables, their `/XRefStm` supplements and `/Prev` sections are checked in lookup order, including empty newest sections used by Word. Newer compressed entries win over older free rows. `/Extends` is a collection hint and does not choose a member's value. The rewrite builds new containers from the redacted objects and drops the old ones, hint data and old revisions, and an empty search still normalizes an admitted source. References to free or missing objects are written as null. A live reference to a compression container, or a reference whose generation disagrees with a live target, refuses the rewrite. Every retained container member is inspected, including unindexed members. A disagreement, incomplete graph, or retained historical match refuses the result; compressed encryption stays refused. Signature, usage-rights, dynamic-XFA and active-content refusals also apply to compressed dictionaries. Page limits still permit searched text on excluded pages. Malformed hex candidates in arbitrary stream data do not hide later valid string tokens.

Whole-block search removes the block's own glyphs and marks its full rectangle, so a neighbouring line stays. Text with no glyph mapping can only go as a rectangle, which is allowed when nothing else is in reach and refused otherwise. Text overlapping a block that isn't part of it is refused.

Rewriting a repeated image or form paints a scrubbed copy, so the original entry is dropped from any resources that no longer paint it. A placement outside the reviewed areas keeps the original. If a reviewed image, its `/SMask` or `/Mask` data, or an inline image survives in unpainted content, or the same data is held by a pattern, soft-mask group or annotation appearance on a reviewed page, `Apply` refuses the output and `VerifyAppliedPlan` reports it.

`TextAndUnderlay` still removes image pixels and intersecting vector paths across the whole mark, so scanned ink under a match is erased, including descenders, while neighbouring OCR text stays. `TextOnly` keeps the image, and refuses when other text reaches the mark over that image.

Selection is refused for partial ligatures, ambiguous ActualText mappings, unsupported clipping or glyph evidence, and any text that overlaps the match or would have more than a quarter of its lower body covered by the mark (including hidden layers, very tight line spacing and diagonal text). Inspect `IsReviewable` and `Findings`: a blocked selection cannot be applied, even when other criteria matched safely. Its reviewed areas never fall back to complete text-object removal. Ordinary `Apply(plan)` also verifies preservation for these areas before returning output. Regex criteria must select non-empty source text; logical-kind criteria require complete-block selection. Glyph geometry remains the reader's positioned width model, rather than an exact glyph-outline guarantee. Complete logical blocks and `TextAndUnderlay` remain the search defaults. Evidence for `TextOnly` includes text and annotation removals; preserved image and vector underlays remain visible in the plan without being counted as removals.

Precise selection retains inherited font state and uses the source text matrix for scaled or sheared glyph bounds. Rewriting preserves imported numeric font resources and fractional review geometry. Independently produced TrueType and CFF regression inputs cover neighboring text, bookmarks and ink preservation; the [viewer checks](../Build/PdfViewerVerification/README.md) describe independent readback and rendering. Outlined letters require a reviewed area because they are vector paths rather than searchable text.

`source.Redactions.ApplyForSharing(plan, hiddenDataOptions, verificationOptions: verification)` applies the reviewed redaction, removes the selected hidden data, and verifies the final bytes. It requires verified hidden-data removal, selection-specific preservation, unchanged page content and geometry, and final redaction checks. It does not bypass active-content or protected-document mutation gates. A selection that changes page content, such as removing optional content, may need to be applied before planning redaction.

Configured removed and retained markers and external validators check the final artifact. A marker in selected metadata can remain until hidden-data removal; it must be absent from the final PDF. The intermediate redaction still requires evidence for every reviewed area and the configured stream and rendering checks.

Save `PdfRedactionSharingResult.ToBytes()` and serialize its `Summary` when sharing content-free evidence; `HiddenData.Report` lists what was removed. For redaction without hidden-data removal, use `redacted.Evidence.CreateShareableSummary()`. These summaries include hexadecimal SHA-256 fingerprints and counts, but omit matched text, search criteria, reasons, paths, and detailed diagnostics. The detailed evidence remains suitable for local review and can contain sensitive document content.

An area also removes what the page keeps about its content without showing it. The page thumbnail and private editor data (`/PieceInfo`) go; a rewritten image loses its `/Alternates`, metadata and OPI data; comments leave the page's content streams; and patterns, soft masks and Type 3 fonts that no longer paint anything are emptied. A form field under the area is removed with its value, or keeps its name without the value when another widget still shows it, and XFA data is dropped. Vector paths inside a Form XObject are removed from the covered placement only.

An area knows what it covers, not where else the same words are. The plan adds a `redaction-plan-text-copies` warning when the covered text also appears in properties, XMP, bookmarks, comments, tags, attachments or unused forms; search for the text to remove or refuse those copies. A search also reads attached ZIP archives, Office documents and PDF files. It refuses the output while an attachment holds the text or cannot be read; `CleanupScope = PdfRedactionCleanupScope.Attachments` removes the attachments.

`Redactions.Apply(areas)` returns no evidence, so it checks the rewritten file itself and throws when content remains in an area, unless `AllowImagePlacementOverlays`, `VisualOverlay` or `RemoveIntersectingPaths = false` asked to keep it.

Two limits apply to any redaction. The gap left in a line has the width of the removed text, so a short list of candidate names can sometimes be told apart by width, and `QuantizedWidth` or `FullLine` widen the mark but not that gap. Some letter-spaced text still needs a search that includes its spaces: words of one or two letters, unevenly spaced letters and part of a spaced number.

Each `PdfRedactionArea` carries two independent policies. `TextOnly` removes selected text while preserving intersecting images and paths, except below invisible text such as OCR over a scan, where the image shows the same words and is redacted too; `TextAndUnderlay` also removes supported intersecting underlay content and fails closed when that cannot be done safely. The appearance can remain exact, merge nearby reviewed marks, round widths to a configured quantum, or cover the effective page line. Verification evaluates residue against the selected content scope rather than treating a deliberately preserved underlay as a failure.

Review surfaces can also author standard PDF `/Redact` annotations and plan them later. Quadrilateral geometry is written as `/QuadPoints` and round-trips as exact destructive geometry:

```csharp
using PdfDocument annotated = PdfDocument.Load("contract.pdf");
annotated.Redactions.AddAnnotation(new PdfRedactionAnnotationOptions(
    PdfRedactionRegion.Quadrilateral(1, new[] {
        new PdfRedactionPoint(72, 680),
        new PdfRedactionPoint(260, 680),
        new PdfRedactionPoint(250, 710),
        new PdfRedactionPoint(72, 706)
    })) {
    Contents = "Reviewed for removal"
});

PdfRedactionPlan annotationPlan = annotated.Redactions.PlanAnnotations();
```

Rectangle, quadrilateral, polygon, freehand, and grouped review geometry normalize to the same `PdfRedactionArea` collection used by planning, application, verification, and evidence. Intersection tests retain exact polygon and quadrilateral boundaries for text, annotations, images, hidden text, and pixel rewriting; freehand regions use exact round-capped segments. Destructive granularity still follows the supported PDF object: text is rewritten by glyph, annotations by annotation object, and raster images by pixel. A vector path wholly contained by a reviewed shape can be removed, while a partial intersection fails closed because deleting the complete path would remove paint outside the approved geometry. Raster rewriting selects pixel centers inside the exact shape, so its boundary precision is limited by the source image resolution.

Standard `/Redact` annotations honor every valid `/QuadPoints` quadrilateral instead of collapsing separated marks into the annotation `/Rect`; `/Rect` is the fallback when quad geometry is absent or invalid. Annotation authoring writes exact `/QuadPoints` for quadrilaterals. Polygon and freehand annotations use their bounded `/Rect` because PDF `/Redact` has no equivalent standard path geometry, while direct region planning retains their exact geometry. Annotation authoring defaults to 16 and permits at most 64 normalized areas because the current existing-page annotation writer performs one bounded full rewrite per area.

Text redaction rewrites native text-show operations at glyph granularity. Encoded glyphs outside the reviewed areas retain their original font resource and position; removed glyph advances become `TJ` displacements so adjacent text does not reflow. When a glyph mapping cannot be proven safe, the complete PDF text object is removed instead.

When `verificationOptions` is omitted, `Redactions.Apply(plan)` requires complete stream inspection and managed-rendering checks by default. Supply explicit options, as above, when the workflow also needs removed/retained markers or an external validator.

Permanent redaction invalidates existing signatures. `document.Security.CreateUnsignedDerivative()` performs an explicit full rewrite, removes signature fields, widgets, permissions, and validation-store references, and returns the unsigned bytes plus the number of detected signatures removed. It requires owner authorization for encrypted input and never overwrites the signed source. A host can then apply and verify redaction before starting a new `SignExternal` workflow for the derivative.

## Render and compare

<!-- powerforge:code source="Build/DocumentationExamples/Pdf/Program.cs" region="Render" -->
```csharp
PdfPageRenderResult preview = PdfDocument.Load("Service-review.pdf")
    .Render.Pages(new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse("1"), Scale = 1.5 })[0];
File.WriteAllBytes("Service-review-page-1.png", preview.Bytes!);
```
<!-- /powerforge:code -->

`Render.Pages` renders the pages chosen by `PageSelector`, or every page, through the managed renderer and returns encoded bytes (PNG unless `Format` says otherwise) with per-page diagnostics. `PdfImageExportOptions.ForDisplay()` and `ForPrint()` return the viewing and printing settings; printing checks the printing permission and paints only annotations marked for printing. Use `SaveAsImages` when you want files in PNG, JPEG, TIFF, WebP or SVG, and `Proof` to compare two PDFs.

### Export PDF pages as images

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

using PdfDocument pdf = PdfDocument.Load("input.pdf");

OfficeIMO.OfficeConversionReport previews = pdf.SaveAsImages("preview", new PdfImageExportOptions {
    Scale = 1.5, MaxOutputWidth = 800, MaxOutputHeight = 800,
    PageSelector = OfficePageSelector.Parse("1"), Format = OfficeImageExportFormat.Png
});

pdf.SaveAsImages("page-images", new PdfImageExportOptions {
    PageSelector = OfficePageSelector.Parse("1-3,last"),
    MaxOutputWidth = 1600, MaxOutputHeight = 1200,
    MaxRasterPixels = 20_000_000, Format = OfficeImageExportFormat.Webp
});

using PdfDocument authored = PdfDocument.Create(composer => composer.Content(content => content
    .H1("Authored PDF")
    .Paragraph(paragraph => paragraph.AddText("The authored model uses the same page renderer."))));
authored.SaveAsImages("authored-page-images");
```

PNG, JPEG, TIFF, SVG, and WebP use the same options, `OfficeConversionReport` and Drawing-owned encoders. Pixel-fit limits apply consistently to vector and raster output, and allocation limits are resolved before a raster buffer is created. Unsupported or simplified PDF operators and resources remain visible as typed image diagnostics.

When the PDF reader can prove a text span's code-to-glyph mapping, SVG export preserves its painted glyph contours and keeps the logical source in accessibility labels. Admitted finite zero-advance spans retain the same treatment. That text uses contours instead of relying on the PDF subset as a browser font; the outlines are not selectable SVG text. Unproven mappings and specialized text layouts keep the existing text-fallback limits. `SvgTextAsPaths` remains the opt-in for eligible caller-authored Drawing text.

PDF text rendering retains affine text geometry, including shear combined with rotation or nonuniform scaling. Source clipping stays in page coordinates, and positioned character and word spacing retain their PDF origins. Glyph outlines transform before text strokes, so the text matrix does not distort stroke widths or dash spacing. Drawings read from PDF pages retain this geometry for raster and SVG export. PDF canvas authoring rejects imported affine glyph text explicitly; writing that drawing into a new PDF needs a qualified glyph-transform writer path. Dashed outline joins can still differ from native PDF renderers at closed-path seams or when a dash starts exactly at a corner.

Scanned-page images support managed CCITT Group 3/4 decoding and packed 1-, 2-, and 4-bit DeviceGray samples. JPEG 2000 (`JPXDecode`) images decode with the managed ISO/IEC 15444-1 decoder, including JP2 palettes, channel definitions, ICC colour boxes and `SMaskInData`; JBIG2 images decode generic, refinement, symbol/text (arithmetic and Huffman) and pattern/halftone regions. Missing scan decoders and malformed scan data fail raster rendering instead of producing a blank successful page. See the [OCR integration](../Sources/OfficeIMO.Pdf.Ocr/README.md#scan-rendering-and-execution-limits) for the decoder limits and scan-to-searchable-PDF workflow.

Convert a source document to `PdfDocument` and use the same paged-image bridge:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Pdf;

using var markdown = MarkdownDocument.Parse("# Page images");
OfficeIMO.OfficeConversionReport report = null!;
using var converted = markdown.ToPdf(new() { OnReport = r => report = r });
IReadOnlyList<OfficeImageExportResult> pages = converted.ToImages();
```

Inspect `report.Diagnostics` for source conversion findings; the `Diagnostics` of each page contain rendering findings. Use `PdfReadPage.ToDrawing()` only when an intermediate `OfficeDrawing` is needed. The returned `OfficeDrawingText.Text` keeps decoded, editable text, including multi-letter ligatures. Raster and SVG rendering use the PDF's painted glyphs where the embedded font requires them, preserving the painted order of shaped Arabic text.

Supply replacement fonts and any shaping provider during projection so glyph visibility uses the final font profile:

```csharp
var fonts = new OfficeFontFaceCollection();
fonts.Add("Courier New", File.ReadAllBytes("fonts/CourierSubstitute.ttf"));
OfficeDrawing drawing = document.Pages[0].ToDrawing(fonts);
```

Use the PDF's resolved font family name when registering a replacement. The overload also accepts `textShapingProvider`, `textShapingLanguage`, and `cancellationToken`. Supplied faces replace matching embedded faces and apply to nested drawings. Adding fonts after `ToDrawing()` cannot restore glyphs already discarded by visibility checks.

### Review changes between revisions

For review after page insertion or reordering, align pages and inspect the changed pairs with retained rendered proof and page-linked classifications:

```csharp
PdfDocument revised = PdfDocument.Load("packet-revised.pdf");
PdfReviewComparisonReport review = source.Proof.CompareReview(revised);
foreach (PdfReviewPageComparison page in review.Pages) {
    Console.WriteLine($"Page {page.ExpectedPageNumber} -> {page.ActualPageNumber}");
    if (page.Visual is not null)
        Console.WriteLine($"  {page.Visual.DifferentPixels} changed pixels");
    foreach (PdfReviewChange change in page.Changes)
        Console.WriteLine($"  {change.Kind}: {change.ExpectedText} -> {change.ActualText}");
}
```

`review.PageAlignment` reports inserted, deleted, moved, and changed page candidates. Changed rendered pairs retain expected, actual, and highlighted difference PNGs. Native text is also checked on visually identical pages, so searchable-layer changes remain visible in the report. Native text and image placements can be classified as added, removed, changed, or moved; scan-dominated pages and unsupported differences remain explicitly uncertain. `PdfReviewComparisonOptions` bounds page pairs, content, pixels, and output bytes and accepts visual ignore regions. Classification is review evidence, not a claim about authoring intent or OCR accuracy. An ignored pixel region suppresses a semantic text block or image only when it fully contains that element; a mask over part of a line leaves its text change for review. When setting a custom render scale or background, use the same values for `PageAlignment` and `Visual` so exact-page alignment remains valid review evidence.

### Compare selected rendered page sequences

Use independent page selectors to review short ranges from long PDFs without extracting temporary documents:

```csharp
PdfVisualComparisonReport report = source.Proof.CompareVisual(revised,
    cancellationToken, options: new PdfVisualComparisonOptions {
        ExpectedPages = OfficePageSelector.Parse("120-124,last"),
        ActualPages = OfficePageSelector.Parse("121-125,last"),
        MaxPages = 100
    });
string html = report.ToHtmlGallery("Section review", 96L * 1024 * 1024,
    cancellationToken);
```

Selectors retain caller order and repeated pages. Their first entries form the first pair, their second entries form the second pair, and any remaining entries are unmatched. Null selects every page on that side. `ExpectedPageCount` and `ActualPageCount` are document totals; `ExpectedPageNumbers` and `ActualPageNumbers` contain the selected source pages. Each paired result retains both original page numbers. `UnmatchedExpectedPageNumbers` and `UnmatchedActualPageNumbers` describe selected entries without a partner.

The standalone HTML gallery includes selected scope, totals, pair links, render limitations and SHA-256 identities of the compared snapshots. This comparison checks rendered appearances in the supplied order. It does not infer semantic changes or moved-page alignment; use the separate review APIs above when that analysis is needed. Selected-page, pixel, retained-image and HTML byte limits remain enforced. The legacy shared `selection` argument cannot be combined with independent selectors.

### Mark text changes between two PDFs

`PdfTextRedline` compares the text of two PDFs and returns a copy of the newer PDF with review annotations, plus every change in a format-neutral list:

```csharp
using PdfDocument oldPdf = PdfDocument.Load("contract-v1.pdf");
using PdfDocument newPdf = PdfDocument.Load("contract-v2.pdf");
PdfTextRedlineResult redline = PdfTextRedline.Compare(oldPdf, newPdf);
File.WriteAllBytes("contract-v2.redline.pdf", redline.Pdf);
File.WriteAllText("contract-changes.json", redline.ToJson());
File.WriteAllText("contract-changes.html", redline.ToHtml("Contract changes"));
```

Words are read in reading order from every page, so reflowed lines and moved page breaks are not changes, and an edit that crosses a page break is one change highlighted on both pages. Inserted text gets a green highlight, replaced text a yellow one and moved text a blue one; a red caret marks where text was deleted. Notes on replacements, deletions and moves carry the old text, and each annotation has a pop-up unless `CreatePopups` is false. `Changes` lists every change with its kind, old and new text, and page numbers and page rectangles on both sides; `MaxAnnotatedChanges` caps only the annotations. A PDF without extractable text, such as a scan without a text layer, is refused with an `ArgumentException` naming that side; add a text layer with `OfficeIMO.Pdf.Ocr` first.

`PdfTextRedlineOptions` selects the word alignment (`Myers`, the default, gives the smallest set of changes; `Patience` and `Histogram` align on rare words first), ignores case, turns move detection on or off, and sets work and time limits. When a limit stops the alignment, `Changes.IsComplete` is false and the remaining text is listed as deleted and inserted rather than skipped. The redline compares text only; use `Proof.CompareReview` or `Proof.CompareVisual` for layout, image and rendering differences.

### Snapshot-test generated PDFs

`OfficeIMO.Pdf.Testing` turns rendering and reading into snapshot tests for xUnit, NUnit or MSTest:

```csharp
PdfSnapshot.Verify(invoice, "invoice");
```

The first run writes received page images and a structure file next to the test. Approve them by rerunning with `OFFICEIMO_PDF_SNAPSHOT_ACCEPT=1` or by calling `PdfSnapshot.Accept(directory)`. Later runs fail with a structure diff and an HTML review gallery when text, layout or pixels change. Use `PdfVisualComparer.CompareImages` to compare saved page images directly. The [package README](../Sources/OfficeIMO.Pdf.Testing/README.md) covers options and portable fonts.

## Compliance

```csharp
using OfficeIMO.Pdf;

PdfComplianceArtifact artifact = PdfDocument.Create(pdf => pdf.Content(content => content
        .H1("Archive copy")
        .Paragraph("Retained for seven years.")),
        new PdfCreateOptions { Properties = { Title = "Archive copy" } }.PdfA(PdfComplianceProfile.PdfA2B))
    .CreateComplianceArtifact(PdfComplianceProfile.PdfA2B);
File.WriteAllBytes("archive.pdf", artifact.ToBytes());
```

`PdfA`, `PdfUa`, `ConfigurePdfX` and `FacturX` enable strict generation and saved-artifact checks for their profile. `CreateComplianceArtifact` keeps the exact output bytes with their readiness evidence, so an external validator result can be bound to the same bytes before you claim conformance.

### Generate and assess validator-backed PDF/A

```csharp
using OfficeIMO.Pdf;

var options = new PdfCreateOptions()
    .PdfA(PdfComplianceProfile.PdfA2B)
    .EmbedStandardFont(PdfStandardFont.Helvetica, "SourceSerif4-Regular.otf", "Source Serif 4");
options.Properties.Title = "Archive copy";

PdfComplianceArtifact artifact = PdfDocument.Create(pdf => pdf.Content(content => content
        .Paragraph(paragraph => paragraph.AddText("This artifact is ready for external validation."))), options)
    .CreateComplianceArtifact(PdfComplianceProfile.PdfA2B);

byte[] pdf = artifact.ToBytes();
File.WriteAllBytes("archive.pdf", pdf);

// Runs the installed veraPDF on the same bytes, against the profile of the artifact.
PdfExternalValidationResult validation = await artifact.ValidateWithVeraPdfAsync("/opt/verapdf/verapdf");

PdfComplianceProofReport proof = artifact.AssessProof(new[] { validation });

PdfDeclaredComplianceClaimsReport declaredClaims = PdfDocument
    .Load(new MemoryStream(pdf))
    .AssessDeclaredComplianceClaims(new[] { validation });

if (!proof.CanClaimConformance || !declaredClaims.CanClaimAllDeclaredConformance) {
    throw new InvalidOperationException(proof.ExternalProofSummary + Environment.NewLine + validation.Diagnostic);
}
```

`ValidateWithVeraPdfAsync` takes the path of a veraPDF command that you installed; on Windows that is `verapdf.bat`. OfficeIMO starts it directly, never downloads it, and removes its temporary copy of the PDF afterwards; if the copy cannot be removed, `Warnings` names its folder. It covers PDF/A, PDF/UA and the PDF/A-3 container of Factur-X and ZUGFeRD invoices, and works for opened files too: `PdfDocument.Load("archive.pdf").CreateComplianceArtifact(PdfComplianceProfile.PdfA2B)`. PDF/X and the invoice XML need their own validators, whose result you create with `PdfExternalValidationResult.PassedForArtifact` or its constructor.

- `Passed`: veraPDF finished the check and the PDF conforms. `ValidatorVersion` holds the veraPDF version.
- `Failed`: the PDF breaks the profile. `Diagnostic` has one line for each failed rule, such as `6.1.3-1 (ISO 19005-3:2012, 1 failed check): ...`.
- `Error`: the PDF was not judged, and `Diagnostic` says why: veraPDF or Java is missing, it ran longer than `timeout` (two minutes by default), or its report is unreadable, incomplete or for another file or profile. A PDF that needs a password to open also ends here, because veraPDF is never given one.

From PowerShell, `Test-OfficeDocument -Path ./archive.pdf -Check Compliance -Options @{ Profile = 'PdfA2B'; VeraPdfPath = '/opt/verapdf/verapdf' }` runs the same check.

Formal generation gates are available for PDF/A-1a/b, PDF/A-2a/b/u, PDF/A-3a/b/u, PDF/A-4/4e/4f, PDF/UA-1, PDF/UA-2, PDF/X-1a:2003, PDF/X-3:2003, PDF/X-4, PDF/X-6, Factur-X, and ZUGFeRD. `PdfA(...)` and `PdfUa(...)` enable strict generation and saved-artifact checks. When combined, both declared profiles must pass those checks. `RequireCompliance(...)` selects a strict gate without configuring its prerequisites. For metadata-only preparation, use `ConfigurePdfAGroundwork(...)` or `ConfigurePdfUaGroundwork(...)`. PDF/A-4 stores document metadata in XMP and omits the trailer Info dictionary. PDF/A-4f requires an emitted embedded file. PDF/A-1 is written as PDF 1.4 without transparency, embedded files or layers: images with alpha, shadows, background images and image watermarks are flattened over `PdfXTransparencyBackground` (white by default), and opacity on text or shapes, blend modes, masks and other groups that still need transparency stop generation with a list of what to change. A soft shadow over a coloured area is mixed with that background colour too, so it can show a lighter edge. PNG color emoji and a translucent bottom layer of a layered one are flattened the same way; a translucent layer over another one, or a translucent gradient or SVG glyph, stops generation. Configured embedded files and emitted structure-associated files, including tagged Formula MathML supplements, count toward that requirement; supplements suppressed in untagged output do not. A conformance claim still requires a passing external result for the same profile, SHA-256, and byte length; validators are build-time tools and are not runtime dependencies of `OfficeIMO.Pdf`.

For an opened PDF, `pdf.AssessCompliance(profile, cancellationToken)` checks readback readiness and observes cancellation during inspection. These checks do not independently verify the PDF/A-4f catalog `EmbeddedFiles` name tree or all PDF/A-2 and base PDF/A-4 attachment restrictions. Attachment recovery alone does not prove those requirements; validate the exact saved artifact externally before claiming conformance.

PDF authoring accepts font faces up to 128 MiB each. `EmbedStandardFont` and `PdfEmbeddedFontFamily.FromFiles` check file size before reading and recheck while reading, so use their path overloads when loading files. Byte-array inputs are checked before OfficeIMO copies them. An oversized face throws `InvalidDataException` without changing the authoring options.

### Convert an existing PDF to PDF/A

```csharp
using OfficeIMO.Pdf;

try {
    PdfAConversionReport report = PdfDocument.Load("contract.pdf")
        .SaveAsPdfA("contract-archive.pdf", new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3U });
    Console.WriteLine($"{report.Changes.Count} changes");
} catch (PdfAConversionException refused) {
    foreach (PdfAConversionViolation violation in refused.Report.Violations) {
        Console.WriteLine($"{violation.Reason} at {violation.Location}: {violation.Message}");
    }
}
```

`SaveAsPdfA` and `ToPdfA` target PDF/A-2b (the default), 1b, 2u, 3b, 3u, 4 and 4f. It fixes only what leaves every page drawn the same: it adds PDF/A identification in XMP and an sRGB output intent, removes encryption, JavaScript and forbidden actions, sets annotation print flags, keeps only normal appearances, gives button fields the state dictionary PDF/A requires, files embedded font programs under the entry for their format, removes the encoding of symbolic TrueType fonts when their codes select the same glyphs without it, re-encodes LZW streams, embeds a non-embedded font, including Symbol and ZapfDingbats, from a substitute face when every drawn glyph has the same width and the face's licence allows embedding, and adds ToUnicode maps for the u-levels. To convert an encrypted file, load it with the owner password in `PdfLoadOptions.Password`. PDF/A-3 and PDF/A-4f keep attachments and mark their relationship; PDF/A-1, PDF/A-2 and PDF/A-4 remove them, or refuse the file when `Attachments` is `PdfAAttachmentPolicy.Refuse`. PDF/A-4f requires at least one attachment. PDF/A-1b also removes optional layers that are always shown and transparency groups in which nothing is transparent, and refuses a page that needs transparency, JPEG 2000 or a hidden layer. `Report.Changes` lists every change by object. `SaveAsPdfA` and `SaveAsPdfAAsync` write to a path or a stream and return the report; `ToPdfA` returns the converted document and passes the report to `OnReport`.

`FontSubstitution` chooses where substitutes come from: `PdfAFontSubstitution.InstalledFonts` (the default), `None`, or your own faces with `Supplied(...)`, optionally followed by `ThenInstalledFonts()`. A supplied family is matched by its name against the font the PDF names, its standard substitutes or `Symbol` and `ZapfDingbats`, so a server without those fonts can still convert:

```csharp
var options = new PdfAExportOptions {
    FontSubstitution = PdfAFontSubstitution.Supplied(
        PdfEmbeddedFontFamily.FromFiles("ZapfDingbats", "Fonts/Dingbats.ttf")).ThenInstalledFonts()
};
PdfDocument.Load("form.pdf").SaveAsPdfA("form-archive.pdf", options);
```

PDF/A-4 files are written as PDF 2.0. XMP is the authoritative metadata: the document information dictionary is carried into XMP and removed, or reduced to `ModDate` when the catalog has `PieceInfo`. PDF/A-4 permits JavaScript and some additional-action triggers that PDF/A-2 and PDF/A-3 forbid, so those are kept. PDF/A-4e is not supported.

When something cannot be fixed that way, such as a composite font that is not embedded, an embedded font program that is empty, unreadable or of a format its font cannot use, a drawn code without a glyph, device CMYK under an RGB output intent, or an annotation without an appearance, nothing is produced: `SaveAsPdfA` and `ToPdfA` throw `PdfAConversionException`, whose `Report.Violations` lists every reason by object, and no file is created. To convert files painted in device CMYK, set `OutputIntent` to a `PdfOutputIntent` with a CMYK ICC profile; it is written as a `GTS_PDFA1` intent, and a source that already has an output intent profile is refused. Validate the converted file externally before claiming conformance.

### Generate a fail-closed PDF/X artifact

```csharp
using OfficeIMO.Pdf;

byte[] cmykProfile = File.ReadAllBytes("PSOcoated_v3.icc");
byte[] fontBytes = File.ReadAllBytes("SourceSerif4-Regular.otf");
var options = new PdfCreateOptions()
    .ConfigurePdfX(
        PdfComplianceProfile.PdfX4,
        cmykProfile,
        "FOGRA51",
        PdfTrappingStatus.False)
    .EmbedStandardFont(PdfStandardFont.Helvetica, fontBytes, "Source Serif 4");
options.Properties.Title = "Print-ready report";

PdfComplianceArtifact artifact = PdfDocument.Create(pdf => pdf.Content(content => content
        .Paragraph(paragraph => paragraph.AddText("Generated colors are converted through the CMYK print condition."))),
        options)
    .CreateComplianceArtifact(PdfComplianceProfile.PdfX4);

File.WriteAllBytes("print-ready.pdf", artifact.ToBytes());
```

`ConfigurePdfX` requires a caller-selected CMYK output-device profile because the correct profile depends on the printing condition and profile redistribution terms. For example, the [ICC registry entry for PSOcoated_v3](https://registry.color.org/profile-registry/PSOcoated_v3) identifies it as FOGRA51 and permits use, embedding, and exchange while restricting redistribution. OfficeIMO requires the ICC `prtr` device class, validates the header, declared size, CMYK component count, and a supported output transform, and writes a boolean trapping status (`False` by default). It also creates synchronized Info/XMP production dates, PDF/X identification, document and instance UUIDs, version identity, rendition class, and trapping metadata. It converts generated vector, text, and supported raster colors, applies the selected black-preservation policy, writes production page boxes, and inspects the exact PDF for remaining DeviceRGB content, embedded fonts, prohibited references, and profile-specific transparency. PDF/X-1a:2003 also rejects device-independent color spaces and flattens raster alpha before rejecting any remaining transparency. PDF/X-3:2003 follows the same rules but keeps raster images in RGB with an ICC profile; vector and text colors still become CMYK. PDF/X-4 retains its standard color-management and transparency allowances, while OfficeIMO deliberately emits a conservative CMYK generated-content subset. PDF/X-6 applies the PDF/X-4 rules to PDF 2.0 and stores identification, dates and trapping in XMP only, without an Info dictionary.

For reproducible builds, replace the generated timestamps and UUIDs with an explicit `PdfXProductionMetadata` value through `SetPdfXProductionMetadata(...)`. Reusing the same value produces stable production metadata; create a new document and instance UUID when the output represents a different resource.

Internal readiness is not a certification. Pass the exact artifact to a qualified PDF/X preflight tool and bind its result with `PdfExternalValidationResult.PassedForArtifact`; `PdfComplianceProofReport.CanClaimConformance` remains false when that exact external evidence is absent or mismatched.

For an imported PDF, inspect print concerns before submitting it to a press:

```csharp
PdfDocument incoming = PdfDocument.Load("incoming.pdf");
PdfProductionPreflightReport report = incoming.Proof.PreflightProduction(
    new PdfProductionPreflightOptions { Profile = PdfProductionPreflightProfile.PdfX4Candidate });
foreach (PdfProductionFinding finding in report.Findings)
    Console.WriteLine($"Page {finding.PageNumber?.ToString() ?? "document"}: {finding.Kind} - {finding.Message}");

foreach (PdfProductionFixupProposal proposal in report.FixupProposals)
    Console.WriteLine($"[{proposal.Index}] Page {proposal.PageNumber} {proposal.Box}: " +
        $"{proposal.Bounds.Left}, {proposal.Bounds.Bottom}, {proposal.Bounds.Right}, {proposal.Bounds.Top} — {proposal.Reason}");

// Enter only indices whose finished size and bleed coordinates you verified.
Console.Write("Approved proposal indices (comma-separated, blank to skip): ");
string? response = Console.ReadLine();
int[] approved = string.IsNullOrWhiteSpace(response)
    ? Array.Empty<int>()
    : response.Split(',').Select(value => int.Parse(value.Trim())).ToArray();
if (approved.Length > 0) {
    PdfProductionFixupResult result = report.ApplySelected(approved);
    result.Document.Save("boxes-reviewed.pdf");
    Console.WriteLine($"Remaining findings: {result.After.Findings.Count}");
}
```

The general-print and PDF/X candidate profiles inspect output intents, page boxes, reachable font programs, color and transparency, and placed-image resolution. Findings link to pages and image bounds when the evidence permits. Printable annotations and reachable tiling patterns currently produce indeterminate color or image-resolution findings where their painted content cannot be measured by preflight. Page-box fixups change metadata only; they never extend artwork or supply an ICC profile. Each accepted fixup is applied to the inspected PDF snapshot and the result is reopened for a new engine inspection. A qualified external validator is still required for a PDF/X conformance claim.

### Language and table structure in tagged output

Create the document with `new PdfCreateOptions().EnableTaggedPdfCatalogMarkers()` and set its default `Language`. Generated table headers have stable document-local IDs, and data cells reference the applicable row and column headers through `/Headers`. The ParentTree uses bounded number-tree nodes for larger documents.

For positioned text in another language, set the language on a semantic span:

```csharp
document.Content.Canvas(canvas => canvas.Structure(
    PdfCanvasStructureRole.Paragraph,
    paragraph => paragraph.Structure(
        PdfCanvasStructureRole.Span,
        span => span.Text(new[] { PdfTextRun.Create("Bonjour") },
            PdfCanvasTextStructureRole.Span, OfficeLength.Points(36), OfficeLength.Points(36),
            OfficeLength.Points(160), OfficeLength.Points(24)),
        new PdfCanvasStructureOptions { Language = "fr-FR" })));
```

Descendants inherit the span language. Set `Language = "en-US"` on a nested span to return to the document language. PDF 2.0 structure elements declare the PDF 2.0 namespace, including the single Document child of the structure root.

Tagged native lists declare their label style. For custom canvas lists, set `PdfCanvasStructureOptions.ListNumbering` on the `List` structure, for example `PdfListNumbering.UpperRoman`. List labels contain inline `Span` text. The `Ordered`, `Unordered` and `Description` styles require PDF 2.0.

For PDF/UA-2 canvas navigation, add named destinations and outlines inside the `Structure` container that they target. The writer retains the page destination and adds the matching structure destination; a target outside tagged content is rejected when the strict PDF/UA-2 profile requires it.

### Generate a formal e-invoice carrier

```csharp
using OfficeIMO.Pdf;

byte[] invoiceXml = File.ReadAllBytes("factur-x.xml");
DateTimeOffset invoiceModifiedAt = File.GetLastWriteTimeUtc("factur-x.xml");
byte[] fontBytes = File.ReadAllBytes("SourceSerif4-Regular.otf");

PdfDocument.Create(pdf => pdf.Content(content => content
        .Paragraph(paragraph => paragraph.AddText("Invoice preview"))),
    new PdfCreateOptions()
        .FacturX(
            invoiceXml,
            relationship: PdfAssociatedFileRelationship.Alternative,
            textFallbacks: PdfTextFallbackFeatures.None)
        .SetEmbeddedFileModificationDate("factur-x.xml", invoiceModifiedAt)
        .EmbedStandardFont(PdfStandardFont.Helvetica, fontBytes, "Source Serif 4")
        .RequireCompliance(PdfComplianceProfile.FacturX))
    .Save("invoice.pdf");
```

Factur-X/ZUGFeRD hybrid containers support only PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1. PDF/A-4, PDF/A-4e and PDF/A-4f do not satisfy the invoice compliance profile; their general PDF generation and attachment capabilities follow their own profile requirements.

The XML must be a valid CrossIndustryInvoice payload for its declared MINIMUM, BASIC WL, BASIC, EN 16931 or EXTENDED profile. The formal carrier gate checks the PDF/A-3 attachment, metadata, font, Unicode and profile-specific invoice rules before writing; exact-artifact PDF/A and invoice-validator results are still required before claiming conformance.

#### Edit existing invoice XML before attaching it

Header edits to existing CII or UBL invoice XML belong to `InvoiceSourceDocument` in [OfficeIMO.Invoicing](../Sources/OfficeIMO.Invoicing/README.md). It replaces an existing number, date or reference while retaining unfamiliar XML content, and its bytes go to the carrier method above:

```csharp
using OfficeIMO.Invoicing;
using OfficeIMO.Pdf;

var invoice = InvoiceSourceDocument.Load("invoice.xml")
    .With(new InvoiceSourceEdits(number: "INV-2026-0042", issueDate: new DateTime(2026, 9, 6)));

invoice.Save("updated-invoice.xml");
var options = new PdfCreateOptions().FacturX(invoice.ToBytes());
```

Omit `conformanceLevel` to derive canonical XMP metadata from the XML guideline. An explicit conflicting profile, an unknown guideline, or an ambiguous declaration is rejected. Generation and exact PDF readback also check XML/XMP agreement when metadata and attachments are supplied separately. The low-level Factur-X/ZUGFeRD carrier methods accept at most 16 MiB of invoice XML. File overloads check this limit before buffering. Split or reduce a larger XML payload before attaching it; this limit does not establish schema or business-rule validity. The XMP `version` is `1.0`, not a Factur-X release number. The application must keep visible invoice content and XML consistent and validate the resulting invoice/PDF pair for its declared profile.

### Generate a visible invoice and its XML from one snapshot

Use the optional [OfficeIMO.Invoicing.Pdf adapter](../Sources/OfficeIMO.Invoicing.Pdf/README.md) to render a typed invoice and embed its captured CII XML. The adapter owns `PdfInvoiceDocument`; `OfficeIMO.Pdf` depends only on `OfficeIMO.Core` and keeps only the low-level XML carrier.

## Convert

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var word = WordDocument.Load("proposal.docx");
word.SaveAsPdf("proposal.pdf");

PdfDocument statement = PdfDocument.Load("bank-statement.pdf");
OfficeIMO.OfficeConversionReport tableReport = statement.SaveAsExcel("bank-statement-tables.xlsx");
Console.WriteLine($"Table reconstruction has loss: {tableReport.HasLoss}");

using var proposal = PdfDocument.Load("proposal.pdf");
proposal.SaveAsHtml("proposal-review.html", new PdfHtmlExportOptions {
    Profile = PdfHtmlProfile.PositionedReview,
    IncludeLinkAnnotations = true,
    IncludeFormWidgets = true
});
```

Each adapter returns an `OfficeConversionReport`. Inspect it, or call `ThrowIfLoss()`, before accepting approximated or omitted content.

To turn a PDF back into an editable Word document, install `OfficeIMO.Pdf.Word`:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;

OfficeConversionReport report = PdfDocument.Load("Service-review.pdf").SaveAsWord("Service-review.docx");
Console.WriteLine($"Loss: {report.HasLoss}");
```

Reconstruction from a fixed-layout PDF is semantic: paragraphs, headings, lists and tables come back as editable Word content, and the report lists what could not be recovered. `OfficeIMO.Pdf.Excel` and `OfficeIMO.Pdf.PowerPoint` follow the same pattern with `SaveAsExcel` and `SaveAsPowerPoint`.

### Conversion adapters

| Package | Role |
| --- | --- |
| [OfficeIMO.Word.Pdf](../Sources/OfficeIMO.Word.Pdf/README.md) | Maps Word documents into PDF primitives. |
| [OfficeIMO.Excel.Pdf](../Sources/OfficeIMO.Excel.Pdf/README.md) | Exports Excel workbooks as PDF. |
| [OfficeIMO.Markdown.Pdf](../Sources/OfficeIMO.Markdown.Pdf/README.md) | Exports Markdown documents as PDF. |
| [OfficeIMO.PowerPoint.Pdf](../Sources/OfficeIMO.PowerPoint.Pdf/README.md) | Maps PowerPoint slides to PDF and imports PDF pages as visual slides or editable detected tables. |
| [OfficeIMO.Html.Pdf](../Sources/OfficeIMO.Html.Pdf/README.md) | Bridges HTML to PDF and PDF to HTML. |
| [OfficeIMO.Rtf.Pdf](../Sources/OfficeIMO.Rtf.Pdf/README.md) | Maps semantic RTF into PDF and logical PDF content back to RTF. |
| [OfficeIMO.OneNote.Pdf](../Sources/OfficeIMO.OneNote.Pdf/README.md) | Explicitly projects offline OneNote hierarchy into a semantic PDF document with loss diagnostics. |
| [OfficeIMO.AsciiDoc.Pdf](../Sources/OfficeIMO.AsciiDoc.Pdf/README.md) | Projects native AsciiDoc through the loss-aware Markdown bridge and combines parser, projection, and PDF diagnostics. |
| [OfficeIMO.Latex.Pdf](../Sources/OfficeIMO.Latex.Pdf/README.md) | Projects the bounded LaTeX profile through the loss-aware Markdown bridge without executing TeX. |
| [OfficeIMO.OpenDocument.Odt.Pdf](../Sources/OfficeIMO.OpenDocument.Odt.Pdf/README.md) | Provides direct ODT and PDF façades with combined OpenDocument and PDF diagnostics. |
| [OfficeIMO.OpenDocument.Ods.Pdf](../Sources/OfficeIMO.OpenDocument.Ods.Pdf/README.md) | Provides direct ODS and PDF façades without Word or PowerPoint dependencies. |
| [OfficeIMO.OpenDocument.Odp.Pdf](../Sources/OfficeIMO.OpenDocument.Odp.Pdf/README.md) | Provides direct ODP and PDF façades without Word or Excel dependencies. |

The generated [PDF conversion support matrix](../Docs/officeimo.pdf-conversion-support-matrix.md) records current direct and composed routes from the canonical [`Docs/pdf-conversion-scenarios.json`](../Docs/pdf-conversion-scenarios.json) manifest. `OfficeIMO.Pdf` projects the dependency-free `OfficeDocumentModel` through `ReaderPdfExportOptions`; `OfficeIMO.Reader.Pdf` keeps a thin compatibility bridge for existing `OfficeDocumentReadResult` workflows. Email, EPUB, and Visio are advertised as direct conversion only when their route-specific artifact gates are proven. Open PDF work is tracked in the repository [roadmap](../Docs/Roadmap/pdf.md).

### Choose converter-friendly text fallbacks

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("proposal.docx");

var options = new WordPdfExportOptions {
    PdfOptions = {
        TextFallbacks = PdfTextFallbackFeatures.Default,
        ResourcePolicy = PdfResourcePolicy.CreateTrustedHost()
    }
}.Profile(OfficeConversionProfile.PrintReady);

OfficeIMO.OfficeConversionReport report = document.SaveAsPdf("proposal.pdf", options);
report.ThrowIfLoss();
```

The Word, Excel, PowerPoint, Markdown, HTML, RTF, OneNote, AsciiDoc, and LaTeX PDF adapters read one `PdfResourcePolicy` from their `PdfOptions`; semantic-projection adapters expose it through the `PdfOptions` of their nested Markdown PDF options. The balanced default enables installed fonts and bounded data URI/package resources for document fidelity while denying arbitrary local files and remote resolver calls. For Word, Excel and PowerPoint this includes embedding installed document-selected fonts, with installed substitutes preferred when a requested Office family is missing. `font-family-substitution` diagnostics identify replacements, and `font-embedding-cost` records actual font-program stream sizes, compression and subset/full-program status. These byte counts exclude font dictionaries and character maps. Use `PdfResourcePolicy.CreatePortableDeterministic()` for reproducible or untrusted conversion, and `CreateTrustedHost()` only when both source and host are trusted. Profiles never grant resource access.

Use `PdfResourcePolicy.CreateLibraryFontDefault()` to allow library-selected installed families while disabling host fonts selected by the source document. HTML uses the same balanced default as the other adapters, so fonts named in the page's CSS can be embedded; select this policy for pages that must not choose host fonts.

`PdfOptions.TextFallbacks` selects the fallback fonts. `PdfTextFallbackFeatures.Default` enables document, monospace, symbol, emoji, and multilingual groups, including CJK, Arabic, and other non-Latin family candidates; OneNote adds that candidate group unless fallbacks are `None`. Candidate selection does not read installed fonts unless the resource policy allows it.

On Windows, local font discovery includes fonts Office has already cached in its cloud-font folders. Numeric filenames are resolved through family folders and font metadata. The selected fonts follow the same resource and embedding rules.

`PdfCreateOptions.RegisterEmbeddedFontFallbacks` preserves caller-registered embedded fonts in compatibility slots. It fills vacant slots and chooses an available replacement when a fallback segment needs an occupied slot. Replacing the fallback set refreshes slots still owned by the previous set while preserving later caller registrations. It also preserves caller-owned named families, including their bold and italic faces, when a fallback candidate requests the same normalized family name. The fallback uses a separate resource, and runs from the reusable fallback plan resolve that resource through the current `PdfCreateOptions`; callers do not need to rewrite the planned run's family name. A later explicit family registration retains caller ownership. Named fallback plans and explicit named-run mappings preserve literal resource-family names containing commas or backslashes instead of interpreting those names as fallback lists. Unambiguous ordinary names keep the same public run-family value.

`PdfEmbeddedFontFallbackSet.RegisterFonts` installs the supplied slot and named-family mappings directly and can replace those mappings. Coverage scans inspect candidates in priority order; later candidates remain unparsed when an earlier candidate covers the text. A candidate that must be inspected still needs valid font data. Missing-font substitution can change glyph metrics and line breaks even when the substitute covers every character.

### Related packages and docs

- `OfficeIMO.Pdf` provides first-party PDF parsing, layout, writing, rendering, password security, and signature structure. Optional CMS, DER, and X.509 services come from an explicitly supplied `OfficeIMO.Security` provider.
- Source-format adapters map their document models onto the neutral `OfficeDocumentModel`; PDF projection remains owned by this package.
- Explicit `Location.LogicalOrder` takes precedence over local paragraph indexes. With `PdfProjectionPagePolicy.ContinuousFlow`, it also takes precedence over physical page order. Automatic page headings are omitted with `MODEL_SOURCE_PAGE_LABELS_OMITTED` when they would interrupt that order.
- Page and document table views are reconciled by source scope and occurrence count. Distinct equal tables remain in the output. An unlocated aggregate that matches several page scopes is retained with `MODEL_TABLE_CORRELATION_UNASSESSED` rather than assigned to an inferred page.
- Neutral-model raster assets retain their aspect ratio and scale down to the configured page content area. Source diagnostics keep their severity and an explicit `lossKind` attribute (`None`, `Approximation`, `Omission` or `Failure`) in the PDF report; absent or invalid categories use the severity default, and errors remain failures.
- See the [PDF current-state guide](../Docs/officeimo.pdf.current-state.md) for the detailed capability inventory and known limits.

## Deploy

```csharp
using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(30));
using var input = File.OpenRead("report.pdf");
PdfDocument report = PdfDocument.Load(input, new PdfLoadOptions {
    MaxInputBytes = 32L * 1024 * 1024
}, stop.Token);
PdfDocument selected = report.Pages.Extract(OfficePageSelector.FromRange(1, 2), stop.Token);
selected.Save("selected-pages.pdf", cancellationToken: stop.Token);
```

For a batch job or an uploaded file, set an input limit and pass the job's cancellation token through each operation, as above. Caller-owned input streams remain open. Cancellation throws `OperationCanceledException`. File output is staged before publication; when writing to a caller-owned stream, cancellation can leave a written prefix. Returned documents carry the selected read policy into subsequent operations; an explicit per-operation override applies to the result without changing the source. Filling or flattening forms first checks existing visible appearances against these input limits. The output budget then allows for the appearance content generated by the operation. Splitting to several files prepares every part before saving. Cancellation stops that preparation; once saving begins, the prepared files are published one at a time.

Content streams have their own budgets in `PdfReadLimits`: operations and operands per stream, nesting of forms and marked content (`MaxContentNestingDepth`) and unrestored graphics-state saves in one content stream (`MaxGraphicsStateDepth`). Exceeding one raises `OfficeLimitExceededException` naming the limit.

`Save(...)` and `SaveAsync(...)` throw on failure; `PdfSaveOptions.LossPolicy` controls writer-time fidelity rejection. Adapter `SaveAsPdf(...)` methods return an `OfficeConversionReport` with source and output diagnostics. The [migration guide](../MIGRATION.md) maps APIs that changed in earlier releases.

### Read limits

`PdfReadLimits` bounds the memory and work a document can demand. The defaults are sized so valid real-world files open, render and extract: a 6 MB inline image dictionary, a dense vector figure or a structure tree with tens of thousands of entries in one array stays within them. `PdfLoadOptions.UntrustedDefaults` selects strict parsing and tighter limits for uploads and other files from outside your organization:

| Limit | Default | `UntrustedDefaults` |
| --- | ---: | ---: |
| `MaxInputBytes` | 512 MiB | 64 MiB |
| `MaxIndirectObjects` | 500,000, more for large files | 100,000 |
| `MaxRawStreamBytes` | 256 MiB | 32 MiB |
| `MaxDecodedStreamBytes` | 256 MiB | 64 MiB |
| `MaxTotalDecodedStreamBytes` | 512 MiB | 128 MiB |
| `MaxObjectCharacters` | 16,000,000 | 1,000,000 |
| `MaxTokensPerObject` | 1,000,000 | 100,000 |
| `MaxContentOperations` | 16,000,000 | 1,000,000 |
| `MaxContentOperands` | 16,000,000 | 1,000,000 |
| `MaxClippingIntersectionWorkPerPage` | 5,000,000 | 1,000,000 |
| `MaxPositionedTextCharactersPerPage`, `MaxPositionedTextWorkCharactersPerPage` | 1,000,000 | 100,000 |
| `MaxPositionedTextProjectionCharactersPerPage` | 10,000,000 | 1,000,000 |
| `MaxTextSearchMatches` | 1,000,000 | 100,000 |

Unless you set `MaxIndirectObjects`, it grows with the file: one object for every 32 bytes of the file and its decoded object streams, counting at most eight times the file size, so a tagged specification of several thousand pages opens and a small file that claims millions of objects does not. A value you set stays the limit. Other limits share the default value in both profiles. Each draw of a form counts as 16 operations towards `MaxContentOperations`, which applies to each page or form content stream on its own, so one stream can draw forms about 1,000,000 times by default and about 62,500 times in the untrusted profile; raise it for a map or plan that repeats more symbols. `MaxClippingIntersectionWorkPerPage` bounds clip-path intersection work per page; dense papers and drawings need a few million, and raising it also raises render memory because each element keeps its clipped geometry. A file that exceeds a limit fails with `OfficeLimitExceededException`, whose `LimitName` is the name of the option to raise, with the configured value in `Limit` and the value reached in `Actual`. Content nested deeper than the thread's call stack allows stops the same way; page rendering skips only that nested form and reports `render.resource.form-nesting-stack-limit`, and an element beyond the rasterizer's per-element work limit is omitted with `render.raster.element-work-limit`.

### Choose a deployment path

Install only the packages your application needs:

| What you need | Package or provider | What to deploy |
| --- | --- | --- |
| Create, read, fill forms and organize PDFs | `OfficeIMO.Pdf` | Managed .NET libraries; no Office installation or browser |
| Render saved HTML templates | `OfficeIMO.Html` | Managed renderer and its HTML/CSS parser packages; provide fonts for your document's languages |
| Full OpenType text shaping | Optional `OfficeIMO.Drawing.HarfBuzz` | The provider's native files for your operating system and architecture |
| Capture a live website that uses JavaScript | Optional `OfficeIMO.Html.Pdf.Browser` | HtmlTinkerX and a supported Chromium installation |
| Read scanned text | Optional `OfficeIMO.Pdf.Ocr` and an OCR provider | The selected provider and its language resources; Tesseract uses a separate process |
| Sign or check certificate-based signatures | Optional `OfficeIMO.Security` | The selected security provider and the signing or trust configuration your application requires |

NativeAOT, browser and container checks apply to the particular packages and workflows exercised. They do not guarantee every optional provider works in every host. See the [NativeAOT scenarios](../Build/Test-AotScenarios.ps1), [HTML deployment guide](../Sources/OfficeIMO.Html/README.md), and [PDF capability guide](../Docs/officeimo.pdf.current-state.md) for the tested routes and remaining limits. Browser rendering is an explicit choice; the managed PDF and template paths do not download or start a browser automatically.
