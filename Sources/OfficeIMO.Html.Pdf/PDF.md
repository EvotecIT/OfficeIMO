# HTML to PDF and paged images

`OfficeIMO.Html.Pdf` owns HTML-to-PDF conversion, PDF-backed image export (PNG, JPEG, TIFF, WebP and SVG) and PDF-to-HTML import. `OfficeIMO.Html` owns parsing, CSS and the provider-neutral layout scene and does not reference `OfficeIMO.Pdf`. Install `OfficeIMO.Html.Pdf` for any of these outputs; it brings `OfficeIMO.Html` and `OfficeIMO.Pdf`.

## HTML to PDF

```csharp
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

string html = """
<h1>Quarterly update</h1>
<p>Generated directly by OfficeIMO.</p>
<table>
  <tr><th>Area</th><th>Status</th></tr>
  <tr><td>PDF</td><td>Green</td></tr>
</table>
""";

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
byte[] pdf = source.ToPdf().ToBytes();
source.SaveAsPdf("quarterly-update.pdf");
```

Set `HtmlPdfExportOptions.BaseUri` to resolve relative hyperlinks such as `terms.html`.
Without a base URI, conversion omits unresolved link annotations and reports
`HtmlRenderHyperlinkTargetUnavailable` while preserving the page content. Links
to fragment targets outside the selected pages are also omitted with that warning.
The same behavior applies to PDF-backed image export. `LossPolicy = OfficeLossPolicy.Fail` still rejects
these omissions when strict conversion is requested.

`ToPdf()` uses the print-paged layout. Set `Profile` on the options when the
PDF should follow another layout contract; the profile decides CSS media, layout
surface and pagination. `PageSet` selects surfaces and `DocumentState` records
whether the source is a static file or an edited snapshot:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

var options = new HtmlPdfExportOptions {
    ViewportWidth = 816,
    PageSize = OfficePageSizes.A4,
    Margins = HtmlRenderMargins.All(24)
};

PdfDocument print = source.ToPdf(options);

options.Profile = HtmlRenderIntentProfile.ScreenMediaPaged;
PdfDocument screenReflow = source.ToPdf(options);

options.Profile = HtmlRenderIntentProfile.ScreenSnapshotPaged;
options.PageSet = HtmlRenderPageSet.Pages(firstPageIndex: 0, pageCount: 2);
byte[] pdf = source.ToPdf(options).ToBytes();
```

To inspect the laid-out surfaces, or to override CSS media, layout surface or
pagination independently of a profile, render an `HtmlRenderRequest` with
`HtmlRenderEngine.Render(source, request)`. Such a custom combination is reported
as unqualified unless its effective axes still exactly match the named profile.

Print paged applies print CSS and normal fragmentation. Screen-media paged keeps
screen CSS while reflowing into page sheets. Screen-snapshot paged preserves one
continuous screen composition and then slices it into fixed canvases. The latter
can split elements at page boundaries. The explicit result retains page order,
dimensions, source offsets, clipping, requested scale and background, provider
identity, and HTML loss diagnostics alongside the combined PDF conversion report.
For stitched output, `SourcePlacements` preserves every contributing source page
or slice and its output offset. Layout, projection, and PDF encoding share one
operation deadline.

For a wide print layout that should fit a fixed paper size, set a CSS layout
width explicitly. The PDF keeps the physical `PageSize`; content and margins are
scaled uniformly after layout. This changes wrapping and page breaks, so choose
the width for the source rather than assuming one width fits every page. CSS
media queries and responsive resources still use the captured `ViewportWidth`.

```csharp
var fitted = new HtmlPdfExportOptions {
    PageSize = OfficePageSizes.A4,
    Margins = HtmlRenderMargins.All(24),
    HonorCssPageRules = false,
    PrintLayoutWidthCssPixels = 1200
};
byte[] fittedPdf = source.ToPdf(fitted).ToBytes();
```

Fitting applies to print-paged reflow. When `HonorCssPageRules` is `true`, the
PDF keeps the resolved authored `@page` size and margins, and fits the chosen
layout width inside their printable area. For example, a source with a
`min-width: 1400px` print layout and `@page { size: 330mm 427mm; margin: .75in .5in }`
can use `PrintLayoutWidthCssPixels = 1400` without replacing the authored sheet.
An explicit width must exceed the printable area. By default, PDF conversion also fits
visible layout overflow, including fixed-width descendants, tables and root minimum
widths, within a uniform authored sheet. Hidden or scroll-clipped containers and
paint-only shadows do not expand the fitting width. Root overflow propagated from
`html` or `body` clips the final viewport and permits print fitting of the underlying
layout. Fixed-position boxes use the page area inside its margins and repeat on each page.
CSS media queries retain the
physical print context during reflow. Named or page-specific `@page` rules still need an explicit
`PrintLayoutWidthCssPixels`. Set `AutoFitWidePrintContent = false` to keep the
unscaled print layout. Automatic fitting includes positioned content outside the original
sheet; disable it when that content should remain outside a fixed print surface.
The retained render result uses the wider CSS page dimensions; the PDF is the
scaled paper-size artifact.

A prepared HTML report can be exported directly to a file:

```csharp
var report = HtmlConversionDocument.Load("service-review.html");
report.SaveAsPdf("service-review.pdf");
```

The [multi-format report example](../OfficeIMO.Examples/Converters/Html/HtmlMultiFormatReport.cs) also exports editable Word and Excel artifacts from the same prepared source.

## HTML inside a PDF document

`Html(...)` adds HTML to a PDF that you build with `OfficeIMO.Pdf`, between its other content:

```csharp
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

PdfDocument report = PdfDocument.Create(pdf => pdf.Content(content => content
    .H1("Report")
    .Html("<p>Any <strong>HTML</strong></p><table><tr><td>North</td><td>1,200</td></tr></table>")
    .Paragraph(p => p.AddText("Text after it"))));

report.Save("report.pdf");
```

It works wherever the PDF takes content: on a page, in a `Row` column, in `Columns` or in an `Element`. The HTML takes the width of that place without being scaled, starts below the content before it and continues on the next pages, with table headers repeated. Text stays selectable, links and anchors work, and headings join the outline and the tags when the document has them.

The page belongs to the PDF document, so `@page` rules, body margins, fixed elements and running headers of the HTML don't apply. Pass `HtmlPdfExportOptions` for resources, limits, fallback fonts and the loss policy. Its page settings are ignored. As with `ToPdf()`, local files aren't read and images from the web aren't downloaded unless these options allow it. The resource policy of the PDF document doesn't apply to the HTML. `OnReport` gets what can't be kept at the full page width, and the report of `Save` has what couldn't be kept in the actual place. HTML that is wider than its place, such as a box with a fixed width, is reported as `HtmlRenderPrintFitOverflowUnresolved`.

Form fields stay interactive. When two pieces of HTML use the same field name, the second one gets a number, for example `customer-2`.

To resolve relative links and images, pass a parsed `HtmlConversionDocument` or set `BaseUri` in the options.

## ZIP site bundles

Load a ZIP website through `OfficeIMO.Html.HtmlSiteBundle` and convert it with the
same options used for an HTML document:

```csharp
using OfficeIMO;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

using Stream source = File.OpenRead("saved-site.zip");
HtmlSiteBundle bundle = await HtmlSiteBundle.LoadAsync(source);
var options = new HtmlPdfExportOptions();
options.PdfOptions.ResourcePolicy.AllowEmbeddedPackageResources = true;
OfficeConversionResult<PdfDocument> result = await bundle.ToPdfAsync(options);
File.WriteAllBytes("saved-site.pdf", result.Value.ToBytes());
```

The result carries the combined conversion report.
Archive images, CSS and fonts require `PdfOptions.ResourcePolicy.AllowEmbeddedPackageResources`.
Local files and remote resources remain governed by their separate PDF permissions
and an explicitly supplied resolver; loading a ZIP does not enable either permission.
The [bundle loader](../../Docs/officeimo.html-guide.md#load-a-zip-site-bundle) owns entry
selection, input limits, integrity checks and archive resource identities.

## Review every rendered page

Save the finished PDF as page images to compare every page with the source design:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

HtmlConversionDocument source = HtmlConversionDocument.Load("quarterly-update.html");
using PdfDocument pdf = source.ToPdf();
pdf.Save("quarterly-update.pdf");
OfficeConversionReport images = pdf.SaveAsImages("review", new PdfImageExportOptions {
    Format = OfficeImageExportFormat.Png,
    Scale = 2
});
```

The images come from the saved layout, so they show the same pagination as the PDF. Rendering
findings are in the returned report. They do not establish visual equivalence to a browser or
source application.

## Data-driven reports and long tables

Keep data binding outside the renderer. Build finalized, encoded HTML with Razor, Scriban, Handlebars, or the template system already used by the application, then pass that HTML to `HtmlConversionDocument.Parse`. OfficeIMO does not execute JavaScript or template expressions while rendering.

In paged output, table cells measure and wrap through the shared layout engine. A leading `<thead>` and a trailing `<tfoot>` repeat on each table fragment. Use `<tfoot>` for a genuine repeating table footer; put a subtotal or grand-total card that must appear once after the table and give it `break-inside: avoid`. Top-aligned, auto-height tables in one horizontal flex row or one ordinary auto grid row can continue independently, including their repeated groups and following content. See the [parallel-table contract and limits](../OfficeIMO.Html/README.md) before using more complex fragmenting containers.

Ordinary rowspans can cross a safe row boundary without moving their whole row group to the next page. Authored cell, row, row-group and nested block keeps remain effective, and a cut must preserve text lines, atomic content and paragraph widows/orphans. A cell, row or row group taller than a page cannot be kept whole: it starts on a new page and continues on the next ones, below the repeated header. The fragments retain the original cell identity. Content starts at the top of a cell taller than a page, whatever its alignment. Internal row breaks through spans and width-changing span reflow remain outside this bounded contract; changing geometry retains source layout with `HtmlRenderPagePseudoGeometryPending`.

Rectangular, fully opaque table backgrounds with automatic height continue through unused space after a safe row cut. Tables with `border-collapse: separate` carry their own solid left and right borders through that space; collapsed grid rules stay with their rows. Table paint stays behind row-group, row and cell colors. Row-group and row backgrounds stay beneath cell fills, including cells spanning later rows. Repeated headers retain that table backdrop beneath their own colors. Footer reservations remain inside the continuing backdrop, and the final fragment ends after its footer. Background continuation uses static, untransformed boxes without background images, shadows or additional clipping. Repeated headers and footers are painted inside the opacity, transforms and paint clipping around their table. When a transform moves the table up or down by more than the page margin, the table retains its original header and footer paint instead. If pagination crosses that table, `HtmlRenderTableHeaderRepeatSuppressed` and `HtmlRenderTableFooterRepeatSuppressed` report the approximation; `ThrowIfLoss` rejects it.

```html
<table>
  <thead><tr><th>Item</th><th>Qty</th><th>Amount</th></tr></thead>
  <tbody><!-- encoded rows from the application's data/template layer --></tbody>
</table>
<section class="totals" style="break-inside:avoid">
  Total: $7,239.46
</section>
```

For large output, prefer `SaveAsPdf(Stream, options)` over `ToPdf().ToBytes()`, and select forward-only PDF object serialization when the destination need not be seekable:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

var options = new HtmlPdfExportOptions {
    PdfOptions = new PdfCreateOptions {
        ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly
    }
};

using Stream destination = File.Create("purchases.pdf");
OfficeIMO.OfficeConversionReport saved = HtmlConversionDocument.Parse(html).SaveAsPdf(destination, options);
Console.WriteLine(saved.ItemsWritten);
```

This bounds completed PDF page and object payloads and avoids buffering the final artifact inside OfficeIMO. HTML parsing, cascading, and layout still operate on the complete document so CSS page counters, named pages, cross-page fragmentation, and other whole-document rules remain correct. `PdfSerializationReport.IsForwardOnlyLayout` stays `false`; split independently generated documents at the application boundary when a workload requires a hard end-to-end heap ceiling.

## PDF version and file size

HTML conversion writes PDF 1.7 unless you choose a version, and packs PDF objects into compressed object streams behind a cross-reference stream. MHTML, CHM, EPUB and email conversion to PDF render through HTML and write the same form. Compliance profiles keep the version they require, and PDF/X output keeps the classic cross-reference table.

Set the version when a reader or a later tool needs the older form. PDF 1.4 has neither object nor cross-reference streams:

```csharp
var options = new HtmlPdfExportOptions {
    PdfOptions = new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf14 }
};
```

Sixteen-bit PNG images keep their full sample depth from PDF 1.5 on; PDF 1.4 rounds them to eight bits. Edits that rewrite the whole file keep this form, so the file stays small.

## Paged-media and PDF semantics

Tagged output retains source hierarchy for supported text, images and rendered form controls. Inline images stay between their surrounding text, and local-frame content stays within its source-positioned frame scope. Anonymous or generated text and logical `ActualText` replacements retain their source ownership and sequence across paint layers. Flex content keeps that hierarchy when CSS `order`, reverse directions or pagination change where it is painted. Repeated table headers and continued list/table content retain their semantic ancestors across pages. Manual assistive-technology review remains a separate accessibility requirement.

The managed path supports named page rules, margin boxes, page counters, running strings, and running elements. It also maps headings and CSS bookmark controls to PDF outlines, maps supported semantic roles to the tagged structure tree, and marks repeated decorative margin content as PDF artifacts. Presentation MathML keeps its vector paint and searchable logical text inside a tagged `Formula` container. Its description follows the shared accessible-name resolution, then `alttext`, then the logical expression. Tagged formulas carry UTF-8 `application/mathml+xml` associated-file supplements. Exact original standalone MathML survives document cloning and unrelated edits; changed or recovered formulas carry current namespace-aware MathML with a normalization diagnostic. Hidden formulas and untagged output do not emit formula attachments. These associations select PDF 2.0, or PDF 1.7 when configured PDF/A-3 groundwork permits them. Association metadata alone does not establish PDF/A or PDF/UA conformance.

MathML operator spacing uses the [shared rendering contract](../../Docs/officeimo.html-guide.md#direct-html-rendering)
for both PDF and paged image output. Supported form and side spacing affect the
same retained drawing. Unsupported side syntax or detected authored operator presentation in unqualified
embellished contexts retains approximation diagnostics; source attachments do not make those visual
approximations lossless.

An explicit standalone PDF/UA-1 request cannot retain these Formula attachments: PDF/UA-1 requires PDF 1.7, while native structure-associated files require PDF 2.0. `RequireCompliance(PdfComplianceProfile.PdfUa1)` rejects that combination before writing output. Setting `FileVersion` to `Pdf17` does not override the attachment requirement. The converter never drops MathML or changes the requested profile automatically. Callers needing both PDF/UA-1 and the source supplements can explicitly configure PDF/A-3 groundwork alongside PDF/UA-1, provide `MathMlSourceModificationDate` and embedded fonts, and validate the resulting bytes against both profiles. A PDF 2.0 profile is a separate caller choice and requires its own qualification.

Column notes retain note bodies as `Note` elements with unique IDs. Linked call markers remain in their originating paragraph, and return links remain in the note. The logical body follows column flow; notes follow the body of the page on which they start, with continuations belonging to the same note. These structural guarantees do not replace assistive-technology reading-order review.

Set `HtmlPdfExportOptions.MathMlSourceModificationDate` when an archival profile requires a modification date for embedded sources. The renderer does not invent dates.

An emitted tagged Formula MathML supplement can satisfy PDF/A-4f's embedded-file
requirement. For reproducible archival output, supply text and mathematical fonts
explicitly, set `MathMlSourceModificationDate`, request the profile, and validate the
exact saved PDF. See the [PDF compliance contract](../../Docs/officeimo.pdf-guide.md#generate-and-assess-validator-backed-pdfa)
for saved-artifact checks and external validation requirements.

The [math and archive qualification](../../Build/Project/Evidence/2026-09-30/html-master-convergence/math-operator-print-20261020.json) records the selected
ordinary-row operator fixtures and tagged PDF/A-4f archive with explicit fonts,
complete page content, Formula supplement identity, native print comparison,
saved-PDF rendering, exact-artifact external validation and packaged public
consumers. Its declared fixture, font, platform and framework scope applies.

```html
<style>
  @page {
    margin: 18mm;
    @top-center { content: element(report-header, first) }
    @bottom-right { content: "Page " counter(page) " / " counter(pages) }
  }
  .running-header { position: running(report-header) }
  section { break-after: page; -officeimo-pdf-tag-type: Sect }
  section:last-child { break-after: auto }
  h1 { bookmark-level: 1; bookmark-state: open }
  .summary { display: grid; grid-template-rows: 32px 48px }
  .summary-body { display: grid; grid-column: 1; grid-row: 1 / 3; grid-template-rows: subgrid }
  .badge { clip-path: polygon(0 0, 100% 0, 88% 100%, 0 100%) }
</style>
<header class="running-header">Quarterly report</header>
<section>
  <h1>Overview</h1>
  <div class="summary">
    <div class="summary-body"><div>Revenue</div><div>Margin</div></div>
    <div class="badge">Approved</div>
  </div>
</section>
```

`bookmark-level:none` suppresses an automatic heading outline. `bookmark-label:"…"` changes its outline label, and `bookmark-state:open|closed` controls its initial state. `-officeimo-pdf-tag-type` accepts the declared PDF structure roles plus `artifact`/`none` for decorative content. Invalid values keep the normal semantic behavior and produce a typed warning.

Use strict mode when the input must stay inside the declared static contract, and require the PDF-stage report as well:

```csharp
var options = new HtmlPdfExportOptions {
    LossPolicy = OfficeLossPolicy.Fail,
    PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions()
        .EnableTaggedPdfCatalogMarkers()
};

OfficeConversionReport report = HtmlConversionDocument.Parse(html).SaveAsPdf("report.pdf", options);
```

`HtmlRenderResult.ThrowIfLoss()` checks retained layout diagnostics. `ToPdfAsync` returns the combined HTML and PDF diagnostics of the finished file in `Report`, and `result.ThrowIfLoss()` refuses a lossy one. Encoded images carry their own `Diagnostics`; `image.CreateReport().ThrowIfLoss()` checks that completed image-export stage.

## Accessibility validation

HTML-to-PDF enables tagging by default. Use real headings, table headers with
`scope`, list elements, image descriptions, a document title and a language on
`html`. Accessible image names use the shared resolver, including
`aria-labelledby`, `aria-label`, `alt`, and SVG `title`. Explicitly decorative
images remain paint artifacts, including SVG with `role="presentation"` or
`role="none"`.

Set `CheckAccessibility` so the conversion checks its own output, with the exact
media, viewport, caller CSS and resolved stylesheets it used. Each finding is an
`HtmlPdfAccessibility*` diagnostic in the conversion report; errors count as
failures, so `OfficeLossPolicy.Fail` refuses the PDF:

```csharp
using OfficeIMO;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

HtmlConversionDocument source = HtmlConversionDocument.Parse("""
    <!doctype html><html lang="en"><head><title>Service review</title></head>
    <body><h1>Service review</h1><p>All scheduled checks are complete.</p></body></html>
    """);
OfficeConversionReport report = source.SaveAsPdf("service-review.pdf", new HtmlPdfExportOptions {
    CheckAccessibility = true,
    LossPolicy = OfficeLossPolicy.Fail
});
```

The check does not load resources again. Source image-name checks cover
CSS-visible source elements before page selection and clipping.
`HtmlPdfAccessibilityValidator.Validate(source, pdfBytes)` checks a PDF you
already have and assumes default print CSS without caller or externally resolved
stylesheets; use `CheckAccessibility` for documents you generate. `Validate(pdfBytes)` checks the artifact alone and cannot recover
source omissions that were not represented in its tags.

The [accessible report example](../OfficeIMO.Examples/Converters/Html/HtmlAccessibleReport.cs)
embeds the same regular and bold fonts for layout and PDF encoding, uses
`PdfCreateOptions.PdfUa(...)`, and sets `CheckAccessibility` with a failing loss policy. Its
[HTML source](../OfficeIMO.Examples/Converters/Html/Content/Reports/accessibility-review.html)
contains two pages, ordered and unordered lists, row and column table headers,
a described figure, decorative SVG, an internal link, a labelled checkbox and
two-column reading content. Run it from the repository root:

```sh
dotnet run --project Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj -f net10.0 -- --html-accessible
```

The example writes `HtmlAccessibleReport-PdfUa1.pdf` and
`HtmlAccessibleReport-PdfUa2.pdf` to the examples runner's `Documents` directory.
Validate the exact saved files independently, for example:

```sh
verapdf -f ua1 HtmlAccessibleReport-PdfUa1.pdf
verapdf -f ua2 HtmlAccessibleReport-PdfUa2.pdf
```

The [reproducible report evidence](../../Build/Project/Evidence/2026-10-20/html-pdf-accessibility.json)
records the saved-file hashes, fonts, independent profile results and visual
review. Manual assistive-technology acceptance remains separate.

The bounded OfficeIMO validator and independent machine validation have different
roles. Neither establishes the usefulness of descriptions or the complete
assistive-technology experience. Record the PDF hash, PDF reader and screen-reader
versions, then review heading navigation, table-header announcements, list order,
the figure description, the internal link, the checkbox label and the order of
the two reading groups. Check that the decorative rule and repeated page numbers
do not interrupt reading. Record failures and untested tasks explicitly.

## Fonts and text shaping

PDF and image export require glyph coverage in the selected embedded fonts. Missing glyphs produce a structured encoding failure, including under `AllowDiagnosedLoss`. Supply complete font files through `Fonts`, fallback packs or `@font-face`; use `TextShapingProvider` and `TextShapingLanguage` for scripts outside the managed shaping subset. Installed-font fallback depends on the host. Synthetic provider tests establish the API seam, while native script appearance needs separate rendered evidence.

Explicit target font registrations retain their selected bytes in shared layout before painting, including named and standard-slot defaults. Supplied CSS faces keep their family ownership. Retention shares decoded-resource limits and is atomic: a rejected family cannot leave measurement using a program that paint did not retain. Disabling `SystemFontFallback` prevents implicit host discovery; explicitly supplied target bytes remain available.

Library-selected default fonts account for visible flow and referenced page-margin strings and running elements before authoritative pagination. Absolute and fixed sources use the same preparation. Unreferenced running-string assignments do not force a different font choice. Explicit font registrations and resource-policy restrictions retain their existing ownership; font discovery shares the layout operation budget and cancellation.

Page-margin font declarations retain authored order and `!important`, including `font` shorthand resets and supported container-unit lengths in `font-size` and `line-height`. In the horizontal margin context, `cqw`, `cqh`, `cqi`, `cqb`, `cqmin` and `cqmax` use the configured print paper as their viewport fallback. This reference is the caller’s `PageSize` before an authored `@page size` changes the output page; body query containers do not supply margin-box dimensions. Calculated font lengths enter the cascade before their nonnegative range is applied in the actual layout context; a zero margin font size does not paint text. Quoted margin content uses the shared CSS escape decoder, including Unicode escapes and `\A` line breaks. Use the same print-paper setting when comparing browser output. This fallback follows the qualified browser behaviour; it does not establish complete paged-media or vertical-writing conformance.

The first-party font engine loads policy-approved TrueType-glyf OpenType, WOFF 1, CFF/CFF2, and TrueType or CFF2 variable fonts. Single-face WOFF 2 decoding is built in on .NET 8 and newer; extract and register individual faces from WOFF 2 font collections. PDF text uses embedded, subsetted fonts, so it can be searched, selected and copied. This covers OpenType features, small caps, synthetic bold and italic, right-to-left and other shaped scripts, text placed by a configured shaping provider, and TrueType and CFF2 variable fonts, whose selected instance is embedded as a static font. Emoji and other color glyphs from COLR, SVG, CBDT and sbix fonts are painted in color, with gradients and blend modes, over embedded text that is not visible itself. Additive ("plus") COLR compositing is painted as ordinary layering, and the "atop" and "xor" modes are approximate where both layers are translucent; both are reported as `HtmlPdfColorGlyphApproximated`.

Text is painted as vector outlines with its logical `ActualText`, and reported as `HtmlPdfFontProgramOutlined`, when an embedded font can't show it:

- font programs from a custom provider that don't expose a static font file;
- shaped or variable text in a font whose license flags forbid embedding, or forbid the subsetting a variable instance needs. Unshaped text in a static font that forbids embedding stops the conversion instead;
- glyphs the selected font doesn't have, and vertical or leftward glyph advances;
- fonts beyond the 64 named families one PDF can register.

Outlined text can still be extracted and read by assistive technology, but a viewer can't select individual characters in it. In SVG export, a line with right-to-left text keeps one complete logical label.

Font resources may use a recognized font MIME type or the generic `application/octet-stream` and `binary/octet-stream` types. The font decoder still validates their bytes; a generic type does not make an invalid font usable. These routes share resource-count, source-byte, decoded-byte, operation and cancellation limits.

PDF outline expansion remains bounded. The selected program must implement
`IOfficeBoundedFontProgram`; conversion carries cancellation into contour expansion
and enforces `MaxOutlinedTextCharactersPerRun` plus the operation-wide
`MaxOutlinedTextPathCommands` budget. The defaults are 16,384 UTF-16 characters per
run and 1,000,000 path commands per conversion. A run above the character limit
still fails. If the path-command budget is exhausted, conversion stops outlining
and uses PDF text for the remaining runs, with a loss-bearing
`HtmlPdfFontOutlineBudgetApproximated` warning because font appearance or shaping
may differ. Raise the outline budget only for trusted inputs.
Outline-only private-use symbols encountered after exhaustion are omitted with
`HtmlPdfUnavailablePrivateUseGlyphOmitted`, rather than passed to an incompatible
PDF text font.

HTML body text and SVG text share font discovery, including nested SVG viewports, effect groups and tiling patterns. Fonts registered through `options.Fonts` are available to layout and PDF encoding in those groups. Automatic installed-font fallback follows `ResourcePolicy` for both HTML and SVG text; `CreatePortableDeterministic()` requires explicit in-memory or allowed document fonts. Already registered style faces in the requested family remain eligible when the nominal face lacks a glyph. If the selected fonts cannot encode painted text, PDF conversion throws `HtmlConversionException` with the encoding diagnostics before returning a generated document. Logical `ActualText` and accessibility labels do not require painted-glyph coverage.

An `@font-face` rule for a variable font can declare ranges, such as `font-weight: 100 900`, `font-stretch: 75% 125%` or `font-style: oblique 0deg 10deg`. Each weight, width and angle that the text uses gets its own instance, clamped to the declared range and to the limits of the font. Only the styles in use are prepared, up to 64 for each rule, and every instance counts towards the decoded-font byte limit. When a limit is reached, the report says so and the nearest prepared style is used.

Bold or italic text in a font without that face is drawn from the closest face it has, thickened or slanted as browsers do. It stays selectable text with the widths of that face. `font-synthesis: none` turns this off, and `font-synthesis-weight: none` or `font-synthesis-style: none` only one of them. They don't apply to text inside SVG images.

No font-program package or license key is required. Axes selected on the font collection before conversion take precedence over the `@font-face` rule:

```csharp
using System.Collections.Generic;
using OfficeIMO.Drawing;
using OfficeIMO.Html.Pdf;

var options = new HtmlPdfExportOptions();
options.Fonts.FontVariationResolver = request =>
    request.FamilyName == "Report Variable"
        ? new Dictionary<string, float> {
            ["wght"] = 720,
            ["wdth"] = 110
        }
        : null;

options.MaxOutlinedTextCharactersPerRun = 16_384;
options.MaxOutlinedTextPathCommands = 1_000_000;
```

HTML selects `OfficeManagedTextShapingProvider.Instance` when no explicit provider is supplied for a run that needs complex shaping or nondefault OpenType features. The shared Core owner handles the qualified horizontal static TrueType/CFF profile: Arabic joining and required ligatures, Arabic/Hebrew/Latin mark positioning, font-selected contextual substitutions and pair adjustments. It preserves the original Unicode string and complete logical clusters through layout, PDF and paged images. Glyph coverage is still required in the selected face; a matching family name is not proof that another font has the same layout features.

The managed profile uses font-directed canonical composition and Arabic mark ordering, with ZWJ/ZWNJ joining behavior and CGJ ordering boundaries. Nonpainting controls retain their source coverage with zero advance and verified blank outlines. Emoji ZWJ, keycap, skin-tone, flag and tag sequences join through the font's own default substitutions and `dist` positioning; variation selectors select a glyph through the font's variation-sequence map and are skipped when matching ligatures. A supported font lookup can intentionally leave a mark at its zero-advance nominal position when no parent anchor applies; OfficeIMO does not manufacture an anchor or report that valid font-directed no-op as an unavailable provider.

Font-directed Latin reversed by an explicit bidi override, variable mark anchors, layout feature variations and true vertical shaping remain outside this static multilingual profile. It shapes the nine main Indic scripts, Sinhala, Thai, Lao, Khmer and Burmese with TrueType fonts, regular, bold and italic, and finds an installed font for them when the page names none. macOS keycaps use a monochrome system font because Apple Color Emoji isn't loaded. Other scripts that need syllable shaping, such as Tai Tham and Javanese, are reported. Font loading and outlining support does not imply shaping support for every loaded font. If a required operation cannot be interpreted completely, the run retains logical searchable text with `HtmlRenderComplexTextShapingUnsupported`; strict mode rejects that approximation. Arabic composition follows the native shaping profile rather than promising complete UAX #53 conformance.

Shaping uses `TextShapingLanguage` when set, otherwise the computed element language. Measurement and retained painting share that effective language. Eligible horizontal LTR combining-mark runs retain accepted managed glyph positions through painting. Mixed paragraphs retain their separately resolved LTR and RTL slices with the paragraph's direction, selected font and complete source clusters. This directional paint-retention path requires zero letter spacing and word spacing, and its glyph advance must agree with the retained layout width. A CSS bidi override whose pair-positioning context changes that width keeps diagnosed fallback; it cannot claim complete retained shaping. Ineligible complex spacing and non-horizontal paint remain outside that retained-glyph subset; an approximation is reported when the complete provider result cannot be retained, and strict mode rejects it.

Layout-only requests retain the configured default face when `SystemFontFallback` and the resource policy permit it. Visible text measured without a selected program reports `HtmlRenderFontMetricsEstimated`, and `ThrowIfLoss()` rejects that approximation. Register the same covering font bytes and disable `SystemFontFallback` when comparing geometry across hosts or routes.

Register the actual bold face when bold appearance matters. If a requested bold style has only a regular face available, font matching can select that nearest regular face; it does not reproduce the browser's synthetic bold weight. Compare native appearance with the same available faces and synthesis policy.

For complete OpenType GSUB/GPOS shaping, add the optional `OfficeIMO.Drawing.HarfBuzz` adapter and assign its provider to the same options object used by PDF and image output:

```csharp
using OfficeIMO.Drawing.HarfBuzz;
using OfficeIMO.Html.Pdf;

var options = new HtmlPdfExportOptions {
    TextShapingProvider = OfficeHarfBuzzTextShapingProvider.Instance,
    TextShapingLanguage = "ar"
};
options.Fonts.Add("Report Arabic", File.ReadAllBytes("ReportArabic.ttf"));
```

The default managed provider and configured providers can retain an ordinary horizontal RTL Arabic word across eligible inline paint boundaries. Each piece must share the selected bounded monochrome font program, collection face and variation coordinates, with matching font size, language, direction and OpenType features. Letter spacing must be zero, source partitions must preserve complete logical clusters, and slice advances must add up to the complete word. Glyph IDs, offsets, advances and continuation glyphs stay with their logical source through measurement and painting. Forced breaks, bidi controls, emergency word wrapping, inline insets and differing shaping settings lie outside this retained-context subset.

Paragraph bidi also supplies the direction for neutral punctuation. With zero letter and word spacing, eligible horizontal RTL slices retain the provider result requested with that resolved direction, so later output does not infer a new direction from punctuation alone. Font, provider, color-glyph or cluster-retention failures in an otherwise eligible context report `HtmlRenderComplexTextShapingUnsupported`.

HTML PDF output writes admitted glyphs as text from the embedded font, at the positions the provider returned, alongside supported decoration paint. Text whose glyph order or mapping differs from the source carries logical `ActualText`. The [outline cases](#fonts-and-text-shaping) apply to provider results too. An admitted run with no visible outline still keeps its logical text and eligible link bounds. Absence of ink alone does not trigger fresh shaping. Provider acceptance and a clean report do not establish native appearance for every font or script.

Retained PDF text accepts finite nonnegative total pen advances. A zero advance keeps natural glyph placement and logical text without inventing pen width or scaling the glyphs to a minimum paint frame. Negative or nonfinite totals retain diagnosed fallback.

`HtmlRenderPage.CreateDrawing()` also carries admitted glyphs into Drawing output. Generic PDF export through `PdfPageCanvas.Drawing(...)` accepts retained text as unwrapped positioned monochrome slices; attached text decorations, padding, indentation, outline strokes and specialized metric geometry are outside that route and fail explicitly. Separate decoration shapes already present in the Drawing use normal shape output.

Hosts that ship the OfficeIMO portable browser font set can activate its layout
aliases, fallback order, PDF embedding, and substitutions through one reusable
profile. The profile does not embed or download fonts; the host remains responsible
for supplying pinned and licensed bytes:

```csharp
HtmlPortableBrowserFontProfile fonts = HtmlPortableBrowserFontProfile.Create(
    "my-portable-fonts-v1",
    fileName => File.ReadAllBytes(Path.Combine(fontDirectory, fileName)));

HtmlPdfExportOptions options = fonts.CreateHtmlOptions(
    OfficeHarfBuzzTextShapingProvider.Instance);
```

The same `options` instance can drive screen images, browser-print PDF, and
screen-to-page PDF so layout and encoded output use the same fonts.

If the effective shaping provider declines a run that requires complex shaping, OfficeIMO retains logical searchable text and reports `HtmlRenderComplexTextShapingUnsupported`; strict mode rejects that fallback, including outlined-font output. An explicit provider remains the caller's choice; a failed request is not silently retried through a browser.

Install `OfficeIMO.Mhtml.Pdf` when the source is an MHT/MHTML archive. That bridge adds MIME parsing and embedded-resource resolution without putting `OfficeIMO.Email` into ordinary HTML/PDF applications.

Naming is consistent across the direct output APIs:

- `ToPdf()` returns the first-party PDF model; `ToPdf().ToBytes()` returns encoded bytes.
- `ToPdf(options)` returns the model and passes its diagnostics to `OnReport`.
- `ToImage()` and `ToImages()` return image output, dimensions, and diagnostics.
- `SaveAsPdf(path)` and `SaveAsPdf(stream)` write to a destination.
- Async counterparts use the same names with `Async` appended.

## One options shape for PDF and all image formats

`HtmlPdfExportOptions` derives from `HtmlRenderOptions`, so one configured instance can drive PDF and all five direct image outputs.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

var options = new HtmlPdfExportOptions {
    PageSize = OfficePageSizes.A4,
    Margins = HtmlRenderMargins.All(32),
    DefaultFontFamily = "Arial",
    BackgroundColor = OfficeColor.White,
    Scale = 1.5,
    PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions()
        .EnableTaggedPdfCatalogMarkers()
};
options.AdditionalStylesheets.Add("@page { margin: 18mm }");

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
byte[] pdf = source.ToPdf(options).ToBytes();
string svg = source.ToSvg(options);
foreach (OfficeImageExportFormat format in new[] {
    OfficeImageExportFormat.Png, OfficeImageExportFormat.Jpeg,
    OfficeImageExportFormat.Tiff, OfficeImageExportFormat.Webp }) {
    options.Format = format;
    byte[] image = source.ToImage(options).Bytes;
}
```

`ToPdf()` and default image export use paged print layout. Image export serializes that layout through the PDF owner and renders its page scenes, including multilingual font fallback and margin boxes. Select `Mode = HtmlRenderMode.Continuous`, `.Continuous()`, or `ScreenFullPage` explicitly for an unpaginated screenshot. Image scale uses 96 CSS pixels per inch, so `Scale = 1.5` renders at 144 DPI.

## Diagnostics and external resources

Options are reusable configuration and are not mutated with operation results. Request a result when diagnostics matter.

```csharp
var options = new HtmlPdfExportOptions {
    PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost() },
    ResourceResolver = (request, cancellationToken) =>
        Task.FromResult<HtmlResolvedResource?>(null)
};

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
OfficeConversionReport report = await source.SaveAsPdfAsync("report.pdf", options);
options.Format = OfficeImageExportFormat.Png;
var pngResult = await source.ToImageAsync(options);
options.Format = OfficeImageExportFormat.Svg;
var svgResult = await source.ToImageAsync(options);

foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}

foreach (var diagnostic in pngResult.Report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}

foreach (var diagnostic in svgResult.Report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

Resource resolution is opt-in. `PdfOptions.ResourcePolicy` is the host-access gate for local files, remote resolver calls, data URIs, embedded package resources, and installed fonts. `HtmlUrlPolicy` independently validates URL syntax and schemes; timeouts, byte limits, count limits, and stylesheet-depth limits inherited from `HtmlRenderOptions` bound resources after access is granted. HTML defaults to `PdfResourcePolicy.CreateDefault()`: installed fonts, including families named in the page's CSS, bounded data URIs and MHTML package parts are allowed; local files and remote resolver calls are disabled. Use `CreateLibraryFontDefault()`, or set `AllowDocumentFontEmbedding` to false, when the document must not select host fonts. Portable deterministic mode disables installed-font discovery explicitly.

Local files need no resolver. When `AllowLocalFileAccess` is true, as in `CreateTrustedHost()`, `file:` images, stylesheets and fonts load in synchronous and asynchronous conversions; relative references resolve against the document's `BaseUri`, and each file is bounded by `MaxResourceBytes`. A configured `ResourceResolver` is asked first. A document loaded from a file with its default URL policies reads only files in its own directory and below. The boundary comes from the path the document was loaded from, so a `<base>` element cannot move it, and a path that passes through a symbolic link or junction below that directory is rejected. Files elsewhere are rejected with `image-resource-rejected-by-policy` or `stylesheet-resource-rejected-by-policy`. A `UrlPolicy` or `ResourceUrlPolicy` set on `HtmlLoadOptions` (or `Trust = HtmlInputTrust.Trusted`) replaces that boundary.

```csharp
HtmlConversionDocument page = HtmlConversionDocument.Load("site/index.html");
page.SaveAsPdf("index.pdf", new HtmlPdfExportOptions {
    PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost() }
});
```

An image that does not load and has no authored size takes the space of its alternative text, as in a browser, and the conversion report names it.

Under the default policy, MathML can use the renderer's fixed mathematical font
families when a supported installed face is available. CSS cannot use that fallback
list to select another named host font. `AllowDocumentFontEmbedding` still gates
document-selected host families and installed system-UI lists. Disable
`AllowSystemFontEmbedding` or `SystemFontFallback` to prevent installed math
font loading, or supply an in-memory `math` face for portable output. Font loading
retains the shared source-byte, decoded-byte and cancellation limits.

## Command-line conversion

Install `OfficeIMO.Tool` when a script or build pipeline is the desired surface:

```powershell
dotnet tool install --global OfficeIMO.Tool
officeimo html convert report.html --output report.pdf
officeimo html convert archive.mhtml --output archive.pdf
officeimo html capabilities --format json
```

The command uses the same renderer and capability catalog as the .NET API. Host fonts and local and remote resource reads are disabled by default; embedded data and bounded MHTML resources remain available. Supply `--font-family` and `--font-regular` for text outside the standard PDF encoding; `convert` and `render` use the same supplied font family. Standard input/output, caller stylesheets, page limits, atomic file replacement, and explicit embedded fonts for PDF/UA-ready artifacts are supported.

## Explicit document projections

Direct rendering is the normal HTML-to-PDF path. If the desired target is an editable Word document or a Markdown AST, request that target explicitly and then use its PDF converter:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
using var markdownPdf = source.ToMarkdown().ToPdf();

using var word = source.ToWord();
using var wordPdf = word.ToPdf();
```

Those adapters remain separate packages and are not dependencies of `OfficeIMO.Html`.

