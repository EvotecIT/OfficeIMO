# OfficeIMO.Word.Html - Word and HTML conversion

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Word.Html)](https://www.nuget.org/packages/OfficeIMO.Word.Html)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Word.Html?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Word.Html)

`OfficeIMO.Word.Html` converts between HTML and `OfficeIMO.Word` documents. It is for document-shaped HTML that should become editable Word content, and for Word documents that should be exported as HTML.

## Install

```powershell
dotnet add package OfficeIMO.Word.Html
```

## Quick start

```csharp
using OfficeIMO.Word;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Word.Html;
using OfficeIMO;

HtmlConversionDocument source = HtmlConversionDocument.Parse("<h1>Hello</h1><p>Body</p>");
using WordDocument document = source.ToWord(new HtmlWordExportOptions());

string html = document.ToHtml(
    WordHtmlExportOptions.CreateDocumentRoundTripProfile(OfficeHtmlStyle.Report));

OfficeIMO.OfficeConversionReport report = null!;
string exported = document.ToHtml(new() { OnReport = r => report = r });
Console.WriteLine(exported);
```

HTML can also be appended to an existing body, header, footer, or table cell with
`WordDocument.AddHtml`, `WordHeader.AddHtml`, `WordFooter.AddHtml`, and
`WordTableCell.AddHtml`. Body and cell imports accept HTML text or a parsed
`HtmlConversionDocument`; header and footer imports accept a parsed source.
These methods return `IReadOnlyList<WordElement>` containing live
imported elements in document order; `AddHtmlAsync` returns
`Task<IReadOnlyList<WordElement>>`. Paragraphs use the existing run-level Word
projection; nested content remains inside its table or content control. An initial
empty cell paragraph filled by inline HTML is included. Pure section boundaries
are structural and are omitted. The collection is a snapshot; its Word models
remain editable. The parsed HTML source is not modified.

```csharp
document.AddHtml("<p>Body content</p>");
WordSection section = document.Sections[0];
WordHeader header = section.PageSetup.Header;
IReadOnlyList<WordElement> imported = header.AddHtml(
    HtmlConversionDocument.Parse("<p>Report header</p>"), section: section);
section.PageSetup.FirstPageFooter.AddHtml(
    HtmlConversionDocument.Parse("<p>First-page footer</p>"));
```

Header and footer imports default to the first section defining the receiver's
story. When sections share a header or footer, pass `section:` to use that
section's content width for images and tables. The section must belong to the
same document and share or inherit that story; unrelated contexts are rejected
before insertion. The receiver selects the default, first-page, or even-page
story. Synchronous imports remain offline-only; use `AddHtmlAsync` for remote
resources and cancellation.

### Keep a template's styles

By default the importer gives headings the built-in heading styles and turns
inline CSS, stylesheets and `FontFamily` into direct paragraph and run
formatting. To let a template decide how imported content looks:

```csharp
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

using WordDocument document = WordDocument.Load("template.docx");
document.AddHtml(
    "<h1 style=\"font-family: Arial\">Report</h1><p style=\"color: red\">Body</p><p class=\"Note\">Note</p>",
    new HtmlWordExportOptions {
        PreferDocumentStyles = true,
        DefaultParagraphStyleId = "Body Text",
        IgnoreCssFormatting = true
    });
document.Save("report.docx");
```

- `DefaultParagraphStyleId` styles generated body paragraphs that get no
  heading, list, quote, definition or class style. It takes a style identifier
  or name. The document must define it, unless it is an OfficeIMO built-in
  paragraph style, which is then added; otherwise conversion throws
  `InvalidOperationException` before the document changes.
- `PreferDocumentStyles` maps a CSS class to the document's paragraph style
  with that identifier or name. Paragraphs inside a block quote keep a style of
  their own.
- `IgnoreCssFormatting` keeps only structural CSS (`display`, `visibility`,
  `white-space`, page breaks, direction, list markers and sizes) and stops
  writing `FontFamily` to runs. Bold, italic, code, highlighting and links
  from HTML elements still apply.

Built-in styles are found by their built-in name, so a localized template's
heading, quote and caption styles (for example `Titre1` for `heading 1` or
`Citation` for `Quote`) are reused rather than duplicated. A class style wins
over the definition-list styles, and a block quote is indented directly only
when neither the document's quote style nor a class style formats it.

To save an editable report from an HTML file:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word.Html;
var report = HtmlConversionDocument.Load("service-review.html");
using var document = report.ToWord();
document.Save("service-review.docx");
```

See the [multi-format report example](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Examples/Converters/Html/HtmlMultiFormatReport.cs) for a complete report input.

Set `OnReport` on the options when conversion evidence matters:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
OfficeIMO.OfficeConversionReport report = null!;
options.OnReport = r => report = r;
using WordDocument document = source.ToWord(options);

foreach (OfficeIMO.OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.LossKind}");
}
```

`HtmlConversionDocument` is the parsed source model; the document and cell
`AddHtml` string overloads create it with bounded, untrusted-input defaults. It keeps parsing, base-URI handling, resource policy, and source diagnostics in one owner. `HtmlWordExportOptions.Limits` (`HtmlConversionLimits`) bounds HTML nodes, nesting depth and CSS size. `HtmlWordExportOptions.StyleMissingHandler` scopes custom class mapping to one conversion.

The document result path projects bounded, single-surface `position:absolute`, `position:fixed`, and left/right floating regions into editable page-relative DrawingML text-box anchors. Exact offsets, size, native wrapping, solid fill, and z-order are retained. Repeated or fragmented paged regions stay in semantic flow, and CSS background layers or shadows without a Word-native editable equivalent produce stable layout diagnostics. Set `ImportEditableLayoutRegions = false` to keep every region in semantic flow.

## Export profiles and themes

The default options produce readable, accessible HTML that keeps the document's fonts, lists, spacing and table columns. Two factories set up other goals:

- `CreateDocumentRoundTripProfile()` enables editable structure, comments, section metadata, headers, footers, and trusted round-trip details.
- `CreatePrintReviewProfile()` produces a static browser and print review without claiming browser/Word pagination parity.

`ToHtml()` and `SaveAsHtml(path)` produce a complete HTML5 document with source
table formatting and basic document CSS. They do not infer numeric alignment or
add table decoration. Set `DocumentOutput.DefaultStyles` to `None` to supply your
own CSS, to `Link` for a hosted stylesheet, or to `ExternalFile` to write it beside
the saved page. `DocumentOutput.Shell = OfficeHtmlShell.Fragment` returns content
for another page.

Images are embedded by default. `ImageExportMode = OfficeImageExportMode.Files`
writes them to `<name>.assets` beside the saved page, or to `ImageDirectory`, and
links them.
`ImageSourceResolver` maps images stored directly in the document to your own URLs,
for example after uploading them. A null result keeps the chosen mode. Images in
embedded Word documents use that mode without calling the resolver. Resolver URLs and linked
image targets must be web, relative or data URLs, so local file paths never reach
the page.

The other `Style` values, a `Theme`, and both factories use the shared responsive OfficeIMO stylesheet. It styles headings, tables, forms, figures, code, document regions, compact screens, and print output. It does not enable JavaScript, remote execution, or live browser behavior.

`TrackedChangePolicy` selects final, original, or static markup projection without mutating the source document. `FieldPolicy` keeps stored field results by default and can add inert instruction metadata for review; HTML never evaluates Word fields. `ContentControlPolicy` exports inline content controls as disabled form controls by default, which HTML import turns back into content controls; `VisibleContent` exports the formatted text Word shows instead, for previews and read-only copies. Floating-picture wrap, anchor, offset, crop, transform, and supported effect values are written as inert review metadata with an explicit approximation diagnostic rather than claiming Word/browser layout parity.

## What it maps

- HTML headings, paragraphs, inline formatting, links, images, SVG, lists, tables, captions, form controls, notes, headers, footers, and sections into Word content where supported.
- Word document metadata, page breaks, paragraph/run styles with the formatting they give the text, lists, tables, images, SVG, footnotes, endnotes, disabled form controls, comments, headers, footers, and optional CSS back to HTML.
- Supported Word charts as static SVG images using the shared Drawing projection, including pie/doughnut point styles, bubbles, and supported combinations. Generated chart images are always embedded in the HTML, including when source images are written as files. `WordChartRenderedAsImage` reports the loss of native editability; unprojectable charts report `WordChartOmitted`. Chart images share the per-image, aggregate image-byte, and HTML output-character limits.
- Stylesheets, inline CSS, local/remote resources, image policies, resource limits, and diagnostics through explicit options.
- Document language metadata between HTML `lang` and Word settings.

Supported MathML structure imports as editable Word equations even when the
formula has an `aria-label`, including HTML exported from Word. The label remains
an equation-text fallback when no presentation content can be projected.

MathML operators with a recognized `form` or nonblank `lspace`/`rspace` produce
`ContentApproximated` diagnostics with `LossKind.Approximation`: editable Word
math does not retain their authored form and spacing. This also applies to
formulas with an accessibility label and to side syntax outside the shared
renderer's supported grammar. Inspect the `OfficeConversionReport.Diagnostics` passed to `OnReport`
before accepting that approximation. Retain HTML/MathML or use the shared drawing
renderer when exact operator spacing is required.

Imported tables use a default column grid that fits the section text area or containing table cell. Authored table, column, and cell widths retain their native preferred-width meaning.

## Import profiles

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
var safeOptions = HtmlWordExportOptions.UntrustedDefaults;
safeOptions.Limits.MaxHtmlNodes = 5000;

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
using WordDocument safeDocument = source.ToWord(safeOptions);
```

Remote images and stylesheets require the async API:

```csharp
using OfficeIMO.Html;
OfficeIMO.OfficeConversionResult<WordDocument> remote = await source.ToWordAsync(options, cancellationToken);
using WordDocument remoteDocument = remote.Value;
```

Remote image prefetch uses at most `HtmlWordExportOptions.MaxConcurrentResourceLoads` requests at
once. Imports with `MaxTotalImageBytes` stay sequential so responses that exceed the remaining
budget can be rejected before their bodies are read.

- `CreateOfficeIMOProfile()` keeps the compatibility-oriented defaults.
- `UntrustedDefaults` keeps external document resources offline by default and enables bounded conversion. WebP images normalized to PNG are limited to four million decoded pixels; `MaxDecodedImagePixels` configures this limit independently of encoded-byte limits. Oversized images retain their alternative text and produce a diagnostic.
- `CreateTrustedDocumentProfile()` enables document-provided stylesheet links for known-good HTML while keeping resource validation.
- `new HtmlWordExportOptions()` embeds data URI images only; use a trusted/compatibility profile or set `ImageProcessing = WordHtmlImageProcessingMode.Embed` for trusted remote image fetching.
- Local file images are not loaded by default; use a trusted/compatibility profile or add `Uri.UriSchemeFile` to `AllowedImageUriSchemes` for trusted local files.

## Related packages

- Use `OfficeIMO.Word` for Word document creation and editing.
- Use `OfficeIMO.Markdown.Html` for HTML-to-Markdown ingestion.
- Use `OfficeIMO.Html.Pdf` for HTML-to-PDF conversion.

## Deeper docs

- [Word/HTML support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.word-html-support-matrix.md)
- [Repository roadmap](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Roadmap/word.md)
- [OfficeIMO.Word](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Word/README.md)

## Targets and license

- Targets: `netstandard2.0`, `net10.0`; `net472` is included when building on Windows.
- License: MIT.
- Repository: [EvotecIT/OfficeIMO](https://github.com/EvotecIT/OfficeIMO)

## Dependency footprint

- **External:** none of its own; HTML DOM and CSS parsing come through `OfficeIMO.Html` (AngleSharp and AngleSharp.Css).
- **OfficeIMO:** `OfficeIMO.Word`, `OfficeIMO.Html`, and `OfficeIMO.Core`. The bidirectional mapping, resource policy, and diagnostics are first-party.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

## Editable tables and images

Structurally supported ARIA tables become native editable Word tables. CSS matching is preserved from the source document before structural normalization. Unsupported role-table structures remain in document flow with an approximation diagnostic; synthetic nodes do not consume source-node/depth limits.

Linked images retain their media relationships, including images reused in headers and footers. Each occurrence keeps its authored dimensions and intrinsic aspect ratio. Images without authored dimensions fit the available content width, and supported CSS maximum widths are respected with proportional scaling and diagnostics. Preformatted newlines become native Word breaks.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Word.Html` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
