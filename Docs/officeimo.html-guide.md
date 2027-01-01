# OfficeIMO.Html guide

This guide covers the `OfficeIMO.Html` API beyond the [package README](../Sources/OfficeIMO.Html/README.md), which shows installation and a quick start. Coverage and limits are in the [HTML support matrix](officeimo.html-support-matrix.md).

## What the package owns

For selected image batches, set `HtmlRenderOptions.PageSelector = OfficePageSelector.Parse("3,1,3")`. The selection uses one-based positions within the retained surfaces, preserves caller order and repeats, and applies image-count limits to the selected outputs. Image results keep the original page names. HTML layout, PDF output, archives and single-image exports keep their existing page-selection behavior.

It owns the reusable parts that should behave consistently across HTML-to-Markdown, HTML-to-Office, image, and PDF workflows:

- trust-aware parsing profiles and shared source, DOM, CSS, selector, responsive-image, and semantic-metadata limits
- shared HTML, CSS, and data-URI charset handling, including legacy web encodings
- URL policy evaluation and base URI resolution
- owned document snapshots, node queries and edits, with replaceable parser and charset providers
- DOM traversal facts and node/depth limit tracking
- image source discovery and deterministic responsive candidate selection for `img`, lazy-loading attributes, `srcset`, `sizes`, and `picture/source`
- image data URI parsing and media-type extension mapping
- deterministic accessible-name, ARIA heading, EPUB structural-semantic, and logical quote/code/footnote projection
- browser-free HTML layout for continuous and paged output
- structured Presentation MathML routed through the shared OfficeIMO.Core expression and vector-rendering model
- bounded CSS length math, caller stylesheets, deterministic media preferences, running strings and elements, and Unicode-range-aware font fallback packs
- first-party TrueType/WOFF 1, single-face WOFF 2, CFF/CFF2, and variable-font programs, with bounded managed Arabic/Hebrew/Latin shaping and an optional complete OpenType provider
- the render scene and display list that `OfficeIMO.Html.Pdf` paints into PDF and PNG, JPEG, TIFF, SVG and lossless WebP images
- one typed semantic document projection shared by Excel, PowerPoint, and OneNote importers
- executable target capability contracts, preflight analysis, and source-to-target diagnostic provenance
- one operation-scoped resource session for policy, resolution, MIME checks, caching, deduplication, budgets, timeouts, and digests
- fidelity scoring across structure, text, styles, resources, annotations, formulas, charts, geometry, and reopened native artifacts

Markdown, Word, Excel, PowerPoint, RTF, Email, MHTML, and PDF models remain in their owning packages. Those projections are explicit: for example, HTML becomes a `WordDocument` through `OfficeIMO.Word.Html` and a `MarkdownDocument` through `OfficeIMO.Markdown.Html`.

To save a source HTML copy in another directory while retaining its relative resource paths:

```csharp
HtmlConversionDocument report = HtmlConversionDocument.Load("reports/service-review.html");
File.WriteAllText("exports/service-review.html", report.ExportSourceHtml());
```

`ExportSourceHtml()` records the original effective base URI in the document. It preserves source markup; referenced files remain at their original locations. Use `SourceHtml` for the exact original text or `HtmlForConversion` for policy-normalized conversion HTML.

## Load a ZIP site bundle


`HtmlSiteBundle` loads an HTML page and its archived stylesheets, fonts and images
without extracting files or granting network access. Root `index.html` takes
precedence over `index.htm`; otherwise a single HTML entry is selected. Specify
`EntryPath` when the archive contains several possible pages.

```csharp
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

using Stream source = File.OpenRead("saved-site.zip");
HtmlSiteBundle bundle = await HtmlSiteBundle.LoadAsync(source,
    new HtmlSiteBundleOptions { EntryPath = "articles/report.html" });

HtmlRenderRequest request = bundle.CreateRenderRequest(HtmlRenderRequest.Create(
    HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Svg));
HtmlRenderResult rendered = await HtmlRenderEngine.RenderAsync(bundle.HtmlDocument, request);
rendered.ThrowIfLoss();
int pageNumber = 1;
foreach (var page in rendered.ToImages()) {
    page.CreateReport().ThrowIfLoss();
    File.WriteAllBytes($"report-{pageNumber++:D3}.svg", page.Bytes);
}
```

The loader supports stored and Deflate ZIP entries. It checks encoded size, entry count,
actual decoded entry and total sizes, compression ratios and ZIP checksums. It normalizes
leading `./` and backslashes, and rejects traversal, duplicate normalized names and
non-regular entries. Caller streams remain open; seekable streams retain
their original position. HTML parser limits and cancellation also apply.

`ArchiveBaseUri` assigns a virtual HTTP(S) directory to the archive. It changes
relative URL resolution, not resource permissions. Archived resources are served
from snapshots. An explicitly supplied render resolver remains the fallback;
missing resources produce the existing conversion diagnostics. Resource requests
still use the renderer's URL, byte, count and timeout limits.

For PDF output use the [HTML site-bundle conversion API](../Sources/OfficeIMO.Html.Pdf/PDF.md#zip-site-bundles),
which also enforces the PDF embedded-package resource policy. MHTML uses the
separate [OfficeIMO.Mhtml](../Sources/OfficeIMO.Mhtml/README.md) MIME reader and CID resolver.

## Inspect and edit owned HTML


For plain HTML, `WithTheme` returns an independent snapshot with shared visual defaults:

```csharp
using OfficeIMO;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

HtmlConversionDocument source = HtmlConversionDocument.Parse("<h1>Notes</h1><p>Quarterly review</p>");
HtmlConversionDocument styled = source.WithTheme(OfficeTheme.Boardroom);
File.WriteAllText("notes.html", styled.ExportSourceHtml());
byte[] preview = styled.ToImage().Bytes;
```

Authored stylesheets and inline CSS take precedence over the theme. Headings, body text, code, spacing, page margins and declared table headers receive defaults; the source snapshot and its resource policies stay unchanged. Applying another theme replaces the earlier theme stylesheet. Normal parsing and conversion retain the source appearance. The themed snapshot can also use the Word and PDF bridges.

```csharp
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Providers;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown.Html;

HtmlDocument source = HtmlConversionDocument.Parse(
    "<table><tbody><tr id='items'><th>Item</th></tr></tbody></table>").Document;
HtmlElement row = source.QuerySelector("#items")!;
HtmlDocumentFragment cells = AngleSharpHtmlParser.Instance.ParseFragment(
    "<td>Quarterly report</td><td>Approved</td>", row, new HtmlParseOptions());

HtmlDocument edited = source.Edit(document => {
    HtmlElement targetRow = document.QuerySelector("#items")!;
    targetRow.AppendChild(document.ImportNode(cells));
});
HtmlConversionDocument conversion = HtmlConversionDocument.FromDocument(edited);
using var markdownDocument = conversion.ToMarkdown();
string markdown = markdownDocument.ToMarkdown();
byte[] preview = conversion.ToImage().Bytes;
```

`HtmlConversionDocument.Parse` is the document entry point and `Document` is its parsed
tree. Fragments come from the parser provider, `AngleSharpHtmlParser.Instance` or any other
`IHtmlParserProvider`. Full documents and contextual fragments are immutable owned
snapshots. Fragment parsing uses the supplied element and ancestor context, including
table insertion modes, foreign namespaces and ancestor forms. Import a returned
fragment into a mutable destination before insertion; appending it splices its children.

`HtmlConversionDocument.Document` is also an immutable source snapshot. `Edit` clones it and freezes the result;
the original document, retained node handles and cached conversion results remain
unchanged. `Clone` returns a mutable tree for a single owner, while
`HtmlConversionDocument.FromDocument` captures the attached tree, including template
contents, as an immutable conversion snapshot.
Use `NodeId` within an edit lineage and `SnapshotId` to distinguish tree instances.
General-purpose `HtmlDocument.Clone` retains detached nodes and original source
offsets. Conversion capture and conversion edits omit detached editing history;
attached nodes retain their IDs and source offsets. Edited HTML is serialized
from the tree; it does not preserve the original spelling of entities or whitespace
inside tags. Template contents are exposed separately through `TemplateContent`.

The lightweight contracts live in `OfficeIMO.Html.Core`, which has no parser,
graphics, font or browser dependency. `OfficeIMO.Html.AngleSharp` supplies the
current parser, selectors, serializer and web charset labels. Applications needing
only HTML inspection can use those two packages. The conversion/rendering package
still uses AngleSharp and AngleSharp.Css internally; selecting another parser does
not remove those runtime dependencies.

Set `HtmlLoadOptions.ParserProvider` for an alternative inert parser
and `EncodingProvider` for source-byte charset resolution. An explicit
`Encoding` on the options overrides sniffing when `Load` reads bytes. Resource decoding is configured separately:
`HtmlResourcePipeline.TryDecodeStylesheet` and `HtmlDataUri.DecodeText` accept a charset
provider. The default provider retains legacy code-page support and its existing
process-wide .NET code-page registration. HarfBuzz remains an optional typography
provider through `OfficeIMO.Drawing.HarfBuzz`.

The current structural adapter retains a native tree alongside an owned tree when
owned nodes are requested. Conversion-only parsing keeps the owned projection lazy.
Source length is checked before parsing; node/depth limits, including template
contents, are checked after the native parser constructs its tree. For owned input,
`MaxInputCharacters` also bounds aggregate attached names, attribute values, text,
comments and doctype identifiers before copying or native projection. Canonical
source serialization stops when its expanded output exceeds that limit. These are
separate checks: an owned tree can contain data that HTML serialization omits, such
as children of void elements. Cancellation is cooperative, not a hard worker
memory or execution-time limit. Context reconstruction needed by the retained provider
is isolated inside `OfficeIMO.Html.AngleSharp`; consumers retain the same owned API when
the provider changes. Provider-independent CSS execution is being adopted in qualified
vertical slices while the retained CSS provider covers the remaining grammar.

The owned property grammar covers CSS-wide keywords and selected `display`, `visibility`,
`opacity`, `color`, physical width and height constraints, and physical margin and padding
longhands. It represents constant number/percentage calculations, contextual length-percentage
expressions, and legacy or modern sRGB, HSL, and HWB functions as typed values. Computed
opacity is converted to a clamped number, while functional colors use the shared `OfficeColor`
conversion. Width and spacing percentages remain typed at computed-value time and resolve
against the layout reference at used-value time. Inline declarations enter the managed
cascade through the lossless owned style-block parser.

Qualified rules whose declarations stay inside that property slice retain their original
OfficeIMO syntax nodes and selector AST through the cascade, including nested qualified rules
inside style rules and supported `@media`, `@supports`, `@layer`, and `@container` groups.
Direct declaration runs preserve their authored position around nested rules. The owned matcher
handles atomic selector lists, stylesheet namespace bindings, type, universal, id, class,
and attribute selectors, the four structural combinators, selected child/of-type and An+B
pseudo-classes, a single-range `:lang()`, and `:is()`, `:where()`, and `:not()`. Grouped rules use the owned path only
when every selector and declaration is qualified, so a partially understood list cannot
silently change which elements match. For a namespace-qualified selector that also needs a
wider pseudo-class, the owned matcher retains the stylesheet namespace and combinator envelope
while the provider evaluates that pseudo-class against the current element. `:is()` and `:where()`
use forgiving lists, while `:not()` stays strict. `:empty` follows deployed browser behavior:
whitespace text makes an element non-empty and comments do not.

ID and class selectors use ASCII-insensitive matching in quirks documents and
case-sensitive matching in standards and limited-quirks documents. Attribute
selectors keep their own case rules. `:lang()` uses element and ancestor language
declarations, gives `xml:lang` precedence over `lang`, and stops inheritance at an
explicit empty language. A range matches the same language or a hyphenated subtag.

AngleSharp.Css remains in the default package for wider property grammars, dynamic and
relational pseudo-classes, filtered `:nth-child(... of S)`, conditional-group evaluation,
pseudo-elements, unknown at-rules, and other fallback cases. Retained declarations can still use an owned
selector match, including namespace-qualified selectors. OfficeIMO keeps rule order, cascade
layers, computed-style projection, and fallback selection stable while the owned subset grows.
Declaration preservation uses parsed name spans, so declaration-like text inside
URLs or custom-property components stays intact. Provider fallback retains custom
property values, case-sensitive names and importance from the original rule.

Cascade explanations are opt-in so normal rendering does not retain candidate graphs for
every element:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Html.Css;

HtmlConversionDocument source = HtmlConversionDocument.Parse(
    "<style>@layer theme { .status { color: blue; width:calc(24px + 25%) } }</style>" +
    "<p class='status' style='color:lime'>Ready</p>");
var styles = HtmlComputedStyleEngine.Compute(source, new HtmlComputedStyleOptions {
    IncludeCascadeTraces = true
});
HtmlCssCascadeTrace trace = styles[source.Document.QuerySelector(".status")!]
    .GetCascadeTrace("color")!;
HtmlCssCascadeCandidate winner = trace.Candidates.Single(candidate =>
    candidate.Decision == HtmlCssCascadeDecision.Selected);

HtmlComputedStyle statusStyle = styles[source.Document.QuerySelector(".status")!];
if (statusStyle.TryGetTypedValue("width", out HtmlCssPropertyValue? width)) {
    HtmlCssLengthResolutionResult used = HtmlCssMathResolver.ResolveLength(
        width.MathExpression!,
        new HtmlCssLengthResolutionContext { PercentageReference = 640 });
}
```

The trace uses OfficeIMO types only. It reports computed value, inheritance/reset state,
source kind, selector, layer, specificity, importance, source order, winner decision, and
the owned grammar status of each retained candidate. `IsEffective` identifies the authored
declaration that won the local cascade. `InvalidAtComputedValue` identifies a failed custom-property
substitution whose result fell back to inheritance or the property's initial value. A retained provider may normalize a
stylesheet declaration before the cascade sees it; inspect `HtmlCssStyleSheet` when exact
authored spelling and source spans are required. Traces are currently available for the
properties in `HtmlCssPropertyCatalog`. Inline syntax parsing uses the conversion operation's
CSS byte, token, syntax-node, declaration, nesting, and resolved-selector expansion limits; the explicitly unbounded document overload does
not introduce the standalone CSS parser's default input ceiling.

See [the migration guide](Migration/3.5-and-earlier.md#owned-html-documents-and-callbacks) for the
replaced public DOM signatures.

## Shared Office HTML document shell


Office adapters use `OfficeHtmlDocumentShell` and `OfficeHtmlStyle` for consistent semantic, editable round-trip, positioned-review, and print-review output. The embedded stylesheet supplies explicit palettes, readable typography, responsive page regions, tables, forms, figures, code, adapter panels, and print rules without making each adapter maintain a separate CSS implementation.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;

string review = OfficeHtmlDocumentShell.WrapBody(
    "<main class=\"officeimo-document\"><h1>Review</h1></main>",
    new OfficeHtmlDocumentOptions {
        Title = "Conversion review",
        Language = "en-GB",
        BodyClass = "customer-review"
    },
    OfficeHtmlStyle.Report);
```

Pass an `OfficeTheme` as the last argument to use your own colors and fonts. Export options hold the same object as `DocumentOutput`, next to their own `Style` and `Theme`. Set `Shell = OfficeHtmlShell.Fragment` to return a fragment. `DefaultStyles` decides how the stylesheet reaches the page: `Inline`, `Link` to `StylesheetHref`, `ExternalFile` written beside an HTML file saved to a path, or `None`. Adapter-required body classes are retained and `BodyClass` values are appended with stable de-duplication. The shell is presentation only. Parsing, resource policy, layout interpretation, conversion diagnostics, and static execution boundaries remain owned by the managed HTML engine and the destination adapter.

`HtmlTargetCapabilityContracts` describes conversion routes directionally. `HtmlToTarget` and `TargetToHtml` have independent entry points, result contracts, I/O boundaries, diagnostics, profiles, and feature classifications; a missing reverse route is represented by `TargetToHtml == null`. Catalog collections and finalized gallery or conversion results are defensive snapshots; mutable reports remain available only while callers or converters assemble a result.

## Responsive image selection


Use the DOM-independent selector when a crawler, resource broker, or another host
needs the same candidate decision as the renderer:

```csharp
HtmlResponsiveImageSelection selected = HtmlResponsiveImageSelector.Select(
    "small.webp 400w, medium.webp 800w, large.webp 1200w",
    "(max-width: 600px) 100vw, 50vw",
    defaultSource: "fallback.webp",
    new HtmlResponsiveImageSelectionOptions {
        ViewportWidth = 800,
        ViewportHeight = 600,
        DevicePixelRatio = 2
    });

string selectedUrl = selected.Candidate.Url; // medium.webp
```

The selector supports density descriptors and width descriptors normalized by a
bounded `sizes` list. `MaxSizesCharacters` bounds direct selector calls, while
`HtmlConversionLimits.MaxResponsiveImageSizesCharacters` applies the shared conversion
boundary. It evaluates supported media conditions through the shared CSS
media engine, resolves supported CSS lengths and math, keeps the first duplicate
density, reports whether a default `src` supplied the selected candidate, and falls back
to `100vw` when no supported size matches. Resource policy is applied before candidate
selection. Static rendering derives device density from
`HtmlRenderMediaFeatures.ResolutionDpi`.

Density descriptors must be positive finite numbers, such as `1.5x`, `.5x` or
`1e2x`. A leading `+`, a trailing decimal point, zero, negative values and nonfinite
values are invalid. Candidates with invalid descriptors are discarded before
responsive selection.

## Direct HTML rendering


```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

string html = "<h1>Status</h1><p>Generated by OfficeIMO.</p>";
HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
var options = new HtmlRenderOptions {
    ViewportWidth = 720,
    Margins = HtmlRenderMargins.All(24),
    Scale = 1.5,
    MediaFeatures = new HtmlRenderMediaFeatures {
        PreferredColorScheme = HtmlPreferredColorScheme.Light,
        ReducedMotion = HtmlReducedMotionPreference.Reduce
    }
};
options.AdditionalStylesheets.Add("body { color: hsl(215 35% 20%); }");

byte[] png = source.ToImage(options).Bytes;
options.Format = OfficeImageExportFormat.Jpeg;
byte[] jpeg = source.ToImage(options).Bytes;
string svg = source.ToSvg(options);

options.Format = OfficeImageExportFormat.Png;
OfficeConversionReport pngSave = source.SaveAsImage("status.png", options);
var imageOptions1 = options.Clone();
imageOptions1.Mode = HtmlRenderMode.Paged;
imageOptions1.Format = OfficeImageExportFormat.Webp;
OfficeConversionReport webpPages = source.SaveAsImages("status-pages", imageOptions1);
```

HTML image export uses the PDF page scenes. SVG keeps proven PDF glyph contours and the logical source as accessibility labels, including admitted finite zero-advance text. See the [PDF image-export contract](../Docs/officeimo.pdf-guide.md#export-pdf-pages-as-images) for the supported spans and text-fallback limits.

The default style mode keeps OfficeIMO's established document layout in images
and editable output: an uninset body and Arial fallback. PDF output made with
`new HtmlPdfExportOptions()` keeps the Arial fallback but takes a browser's
default spacing, so an unstyled page breaks much like the browser's own print
output: an eight-pixel body margin, 40-pixel indents for lists, descriptions,
quotes and figures, separate margins for each heading level, no extra gap
between list items or below tables, and table cells centered vertically. Author
styles and the `valign` attribute win over all of these. Options created from
existing ones, as in `new HtmlPdfExportOptions(renderOptions)`, keep the spacing
of the options they are given.

Select the bounded browser user-agent defaults when a screen or application
capture should begin with the conventional eight-pixel body margin and generic
serif family:

```csharp
var browserOptions = new HtmlRenderOptions {
    ViewportWidth = 816,
    Margins = HtmlRenderMargins.All(0)
};
browserOptions.UseBrowserUserAgentStyles();
```

Authored CSS such as `body { margin: 0 }` still overrides that margin. The
browser mode is a versioned subset of common user-agent defaults; it does not
claim a complete Chromium stylesheet or cross-platform system-font identity.
Set `DefaultFontFamily` after calling the helper when the application supplies
or requires a particular font family.

Both style modes render a page without a standards doctype in quirks mode, as
browsers do. The first default paragraph, heading or list margin at the top of
the body or a table cell is dropped, and so is a paragraph's bottom margin at
the end of a cell. A form keeps a bottom margin, text fields include padding
and borders in their authored size, and a table starts from the default font
size, weight, style, line height and alignment instead of inheriting them.
Authored CSS still wins. Start the markup with `<!DOCTYPE html>` for standards
rendering, for example when a font size set on `body` should reach table text.
XHTML with an `xmlns` attribute and `iframe srcdoc` documents always use
standards rendering. Unitless lengths, hashless colors and percentage heights
keep standards rules in every page.

Browser mode gives `pre`, `code`, `kbd` and `samp` a generic monospace family
before their children inherit styles. Its fixed medium size is 13 CSS pixels;
`DefaultFontSize` sets the separate standard medium size. Authored absolute
sizes remain absolute: code inside a 20px parent stays at 20px. Relative sizes
retain their origin, so code inside a parent sized at `1.25em` uses 16.25px with
the default settings. Root-relative dimensions and container queries use the
same resolved sizes. Ruby annotation sizing honors authored font settings, and
nested inline text inherits the reduced size. Font selection and fallback still
follow the resource policy.

Unavailable `@font-face` declarations remain in the diagnostic report. They
count as font approximation when rendered text requests the unavailable face;
unused declarations and fallback faces that are never reached are informational.
This attribution uses the original family, weight, style, stretch and Unicode
coverage request before fallback. Resource-policy failures and execution limits
retain their own diagnostics.

Use a named render request when CSS media, viewport behavior, pagination, page
selection, and output format must be independently reviewable. The request takes an
immutable options snapshot. The retained result records the exact profile, surfaces,
source offsets, clipping, requested scale and background, declared providers, and
loss diagnostics before an encoder consumes it. Layout loss checks do not include diagnostics
produced later by an encoder. PDF conversion exposes the combined report through
`ToPdfAsync(...).Report`; each encoded image exposes its own `Diagnostics`.
For a named profile without custom axes, `Profile`, `PageSet` and `DocumentState`
on `HtmlRenderOptions` or `HtmlPdfExportOptions` select the same contract for
`ToPdf` and `ToImages`.
Check the completed output when accepting an artifact.

```csharp
var request = HtmlRenderRequest.Create(
        HtmlRenderIntentProfile.ScreenSnapshotPaged,
        HtmlRenderEncoder.Png,
        new HtmlRenderOptions {
            ViewportWidth = 816,
            PageSize = OfficePageSizes.A4,
            Scale = 1.5
        },
        HtmlRenderDocumentState.EditedSnapshot)
    .WithPageSet(HtmlRenderPageSet.Pages(firstPageIndex: 0, pageCount: 2));

HtmlRenderResult retained = HtmlRenderEngine.Render(source, request);
IReadOnlyList<OfficeImageExportResult> pages = retained.ToImages();

HtmlRenderSurface firstSurface = retained.GetSurface(0);
OfficeDrawing preview = firstSurface.CreateDrawing();
HtmlRenderHitTestReport hits = firstSurface.HitTest(120, 80, new HtmlRenderHitTestOptions {
    InteractiveOnly = true,
    MaxResults = 8
});
firstSurface.TryMapToSource(120, 80, out HtmlRenderSourcePoint? sourcePoint);

HtmlRenderArchiveResult archive = retained.ExportArchive(new HtmlRenderArchiveOptions {
    MaxArchiveBytes = 128 * 1024 * 1024
});
File.WriteAllBytes("screen-pages.zip", archive.Bytes);
```

Default rendering and image export use paged print layout, including `@page` margin boxes. Paged PNG/JPEG/SVG output uses the generated PDF page scene and its embedded fonts. Use `Mode = HtmlRenderMode.Continuous`, `.Continuous()`, or `ScreenFullPage` explicitly for one long screenshot. Both modes use the same font fallback policy.

Named profiles are immutable defaults. Use `WithCssMedia(...)`,
`WithLayoutSurface(...)`, and `WithPagination(...)` to form a coherent custom
combination; use `WithLayout(...)` or `WithAxes(...)` when two coupled geometry
axes must change atomically. `MatchesNamedProfile` becomes false and `Coverage` becomes
`Unqualified` when those effective axes no longer match the named profile.
The encoder and page-set admission rules still apply.

The built-in profiles are `ScreenViewport`, `ScreenFullPage`, `PrintPaged`,
`ScreenMediaPaged`, `ScreenSnapshotPaged`, and `ContinuousVector`.
`ScreenMediaPaged` applies screen CSS and performs paged reflow.
`ScreenSnapshotPaged` completes one continuous screen layout and slices it into
fixed page canvases, so it may split elements. `PrintPaged` applies print CSS and
normal fragmentation. Separate pages, one selected page, a range, and stitched
output are available now. `SourcePlacements` records every source page or slice
and its output offset in a stitched surface. Projection is cancellable and bounded
by `MaxProjectedVisuals`, `MaxPages`, `MaxSurfaceWidth`, and
`MaxSurfaceHeight`.

`HtmlRenderResult.OutputSurfaces` exposes immutable executable surface views for
preview drawings, output-to-source coordinate mapping, and bounded topmost-first
hit testing. Hit testing applies retained transforms and rectangle, rounded, and
path clips, and reports whether each result used transformed bounds or clip-aware
transformed bounds. It does not claim exact glyph, stroke, or arbitrary shape
paint containment.

`ExportArchive()` packages the already selected, ranged, separate, or stitched
PNG/SVG surfaces. The deterministic ZIP contains ordered `pages/page-NNNN.*`
entries plus `manifest.json`; the manifest records request axes and range values, qualification,
dimensions, encoded hashes, clipping, source placements, requested scale and
background, provider IDs, retained HTML diagnostics with source-to-target
provenance, and per-page scale, font, and codec diagnostics. Page encoding loss
participates in both the page and manifest `HasLoss` values. Container adapters
can attach their own evidence without mutating the retained result through
`WithAdditionalDiagnostics(...)`. Image byte limits continue
to come from `HtmlRenderOptions`, while `HtmlRenderArchiveOptions` independently
bounds the final ZIP and manifest. Element-aware placement remains an explicit
unsupported boundary. Inspect `HtmlRenderProfileContracts.All`
or `officeimo html capabilities --format json` for current qualification and encoder
availability.

Set `LossPolicy = OfficeLossPolicy.Fail` when diagnosed fallback is not acceptable. The renderer collects the complete report, then rejects any warning, error, approximation, omission, or failure instead of returning a silently simplified scene.

```csharp
var strict = new HtmlRenderOptions {
    ViewportWidth = 720,
    Format = OfficeImageExportFormat.Png,
    LossPolicy = OfficeLossPolicy.Fail
};

OfficeImageExportResult image = source.ToImage(strict);
```

The static contract includes normal-flow, flex, grid with column and row subgrid, deterministic stacking, positioned `clip` rectangles, basic-shape `clip-path`, paged fragmentation, named pages, running strings and elements, SVG, tagged-PDF semantics, and CSS-controlled PDF bookmarks. Browser-only execution such as JavaScript, animation timelines, live scroll state, and interactive layout is not attempted. Unsupported values that reach the declared feature handlers produce stable diagnostics; selectors outside the bounded selector subset simply do not match. Inspect `HtmlRenderCapabilityCatalog.All`, `HtmlRenderProfileContracts.All`, or the generated support matrix for the exact declared subset.

At supported ordinary-flow sibling boundaries, authored page breaks and a named-page
change share one transition. A plain `page` break retains an accompanying `left` or
`right` requirement; when both sides specify a page side, the following child's
side takes precedence. The destination keeps its page name, including across a
column-flex gap. An empty page needed to reach the requested side counts toward
`MaxPages`.

In supported paged flows, an explicit page break or effective named-page change
ends adjoining sibling-margin collapse. The incoming block retains its top margin,
including when an ordinary wrapper propagates a descendant's break. Siblings and
formatting contexts that ignore that page control keep their existing margin-collapse
behavior.

Legacy `clip: rect(top, right, bottom, left)` clips the whole border box of an
absolute or fixed element, including its background, border and link area. Each
edge accepts a finite length or `auto`; comma-separated and historical
whitespace-separated rectangles are supported. Ancestor rectangles also clip fixed
descendants. Empty rectangles suppress paint and PDF link annotations while
preserving the source DOM, named destinations and heading navigation, including
when screen output is split into pages or stitched into one surface.
`clip: auto` leaves overflow visible; `rect(auto, auto, auto, auto)` clips at the
border box. Clipped form controls use the diagnosed static fallback because PDF
widgets cannot preserve that authored clipping; strict loss policy rejects it.
An unsupported applicable rectangle reports `HtmlRenderClipValueUnsupported`.

CSS transforms and individual scale apply to transformable boxes, including
inline-blocks, replaced content and inline elements blockified by floats, absolute
positioning, flex or grid layout. Ordinary non-replaced inline text,
`display:contents`, table columns and column groups keep their computed transform
declarations but ignore them for layout and paint.

A transformable box with a non-none CSS transform establishes a local padding-box
containing block for absolute and fixed descendants. These fixed descendants
follow that box through pagination; viewport-fixed boxes repeat on print pages.
Heading destinations retain the coordinates produced by enclosing transforms.

Shrink-to-fit sizing for inline blocks, floats and absolute-positioned boxes measures
styled child text, generated content and replaced images or SVG. Atomic child widths
remain intact when adjacent labels or whitespace are normalized.

Inline SVG CSS font sizes use the surrounding HTML font context and the SVG
parent's presentation size when resolving relative units. CSS declarations,
including `inherit`, `unset`, and `initial`, take precedence over presentation
attributes. Unsupported SVG syntax remains visible in the conversion diagnostics.
`use` elements and `url(#id)` references also find symbols, gradients and clip paths
that another inline drawing of the same document defines, such as an icon sprite.

In paged output, viewport units such as `100vh` refer to the page area inside the
margins, so a section with `min-height:100vh` fills exactly one page.

Inline SVG without intrinsic dimensions uses its resolved painted object size as the
vector viewport, including `object-fit` sizing and cropping. The element's CSS
background and the SVG's supported strokes remain in the same retained scene
for screen, print, and screen-to-page output. The
[HTML support matrix](../Docs/officeimo.html-support-matrix.md) lists supported
SVG capabilities and known limits. Font and page defaults can change geometry
across these output intents.
When a caller supplies an SVG raster codec, inline SVG reaches that fallback only
if the shared SVG safety predicate accepts its authored dimensions and resource
work. Rejected inline content receives an omission diagnostic.

Iframe `srcdoc` content is laid out as an independent replaced viewport with the
browser default 300 by 150 CSS-pixel intrinsic size, overridden by CSS or `width`
and `height` attributes. The child uses the selected screen or print media context,
keeps its own base URI and styles, clips overflow at the iframe content box, and
retains searchable text in PDF output. `MaxFrameDepth` defaults to eight and may be
lowered for stricter workloads. Layout-operation and repeated-background tile limits
apply cumulatively to the root and all rendered frame viewports. Static rendering does not fetch an iframe `src`;
the runtime application workflow supplies captured same-origin frame bodies through
an isolated render clone.

CSS `display: table`, `inline-table`, `table-row`, `table-cell`, and table row groups use the same grid as native HTML tables. Adjacent cells in ordinary block flow receive anonymous table and row boxes; ordinary content inside rows receives anonymous cells. These boxes preserve the original DOM's selectors, inherited text styles and links, and fit beside neighboring floats. An `inline-table` remains an atomic box between surrounding text. CSS presentation alone does not give these boxes accessibility table roles; native elements and explicit ARIA roles retain their semantics.

In-flow `::before` and `::after` text on tables, rows, row groups, cells and captions participates in layout. Printed link destinations such as `content: attr(href)` retain their text and link actions. Generated blocks include their authored widths, padding, borders and margins.

Absolutely positioned `::before` and `::after` boxes whose own element is their containing block use all four insets: opposite insets stretch an automatic width or height, percentages resolve against the containing box, and automatic margins centre a sized box. Generated boxes with a flex or grid display align their text inside the box, and an empty `content` string still creates a flex item, such as a divider line. A generated flex or grid box that mixes images with text keeps normal flow, a generated flex item with an image and text keeps only the text, and explicit tracks on a generated grid box are not sized. These cases report `HtmlRenderFlexLayoutPending` or `HtmlRenderGridLayoutPending`.

A horizontal rule is an ordinary block. An authored border style replaces the default one-pixel line on its side, an authored background replaces the line altogether, and `height` and `width` size the box. `<center>` and the `align` attribute on `div` and table parts also move child tables and sized blocks, while text inside a nested table returns to its own alignment.

Preformatted blocks preserve spaces and line breaks through nested styled text and generated content. Set `white-space: normal` when that text should use ordinary whitespace.

Paged tables use the same layout and retained scene for PDF, SVG, and raster output. Tables fragment at legal row boundaries unless whole-table `break-inside:avoid` is authored. Ordinary scroll containers with `overflow:auto` or `scroll` flow across pages at legal boundaries. Use `break-inside:avoid` to keep a panel together; authored clipping and bounded scroll snapshots still apply. The final repeated footer completes the table; a following authored page break, page-name change or page-side request does not generate another table continuation. Distinct empty successor boundaries remain separate.

Negative child margins retain their signed flow advance inside cells. Visible paint beyond the final row can continue through safe page cuts without enlarging that row. Ordinary horizontal cell content uses the final row or rowspan geometry for authored overflow clipping, while cell backgrounds, borders and outlines retain their own paint. Exact browser appearance for clipped cell fragments is not qualified.

With `table-layout:fixed` and a definite table width, absolute column and first-row cell widths remain minimums. With zero borders and spacing, two 80px columns expand a 100px table to 160px. Declared column widths take precedence over cell widths; percentage requests share the space remaining after absolute minimums. Inline placement, centering, clipping and page continuations use the resulting table width. Intrinsic measurement uses the same row order and border insets as painting, keeping following inline content outside the table's used box.

Auto layout considers styled cell text and generated content, block line boundaries, atomic inline boxes, replaced images, column spans, and fixed-width visible descendants without feeding percentage widths back into intrinsic track sizing. Auto columns retain unbreakable content minimums and distribute surplus in proportion to preferred content widths, with automatic, absolute and percentage width requests retaining their allocation priorities. Conflicting percentage requests fit within the used table width in source-column order while preserving content minimums. A percentage on a spanning cell retains existing column percentages and distributes only its remaining request, weighted by the other columns' preferred widths. Empty tracks share that request equally; internal spacing is counted once. Empty cells contribute their authored edges without an invented content width; a zero-padding empty column can have zero width. These rules also apply when a minimum width, caption or flex container determines the table width. A repeated `col` declaration supplies its width to each column; a spanning cell includes the spacing between its columns. Continuations retain the original table's column contributions when page height changes. Rowspans can continue at row boundaries and at safe content positions within a row. The shared paginator can consume available blank source space after cell content, while every overlapping cell can veto a cut. Ordinary rows that fit a fresh body slot prefer their existing row boundaries; oversized rows and rows crossed by a span expose safe interior intervals. Content-free rows retain their discrete boundaries. Text line carriers, atomic content, nested block keeps and paragraph widows/orphans protect unsafe cuts; authored cell, row and row-group keeps retain cohesive spans. Spanning fragments retain source text and structure identity. Cell content keeps its source alignment; fragment-specific middle/bottom realignment, transformed or vertical cell content, and nested table repetition across these cuts are not qualified. A width-changing continuation across a rowspan retains its source layout with `HtmlRenderPagePseudoGeometryPending`. `break-inside: avoid` on rows and row groups, `break-before` and `break-after` on rows, and aligned line breaks inside oversized multi-cell rows participate in pagination. `thead`/`tfoot` use their CSS table-group defaults; any row group can opt into or out of repetition with `display: table-header-group`, `table-footer-group`, or `table-row-group`. Only the first source group of each header/footer kind receives that placement and repetition behavior; subsequent groups retain ordinary row-group order. Repeated fragments retain the original table, row, and cell structure identity for tagged PDF. When an avoided or otherwise atomic row is taller than an empty page, the paginator makes bounded progress and reports `HtmlRenderForcedFragment` against the table source.

Columns continue on every page with the width and height of that page, also when pages differ in size, and their content stays in reading order. Text beside a float goes on in the same way. Where a float, a positioned box or a table cell crosses to a page of another width, the content around it keeps the width of the page it started on, and the document reports `HtmlRenderPagePseudoGeometryPending`. On a page that only differs in height, such a box continues without that report.

Generated content on table, row and row-group boxes that is floated, absolutely or fixed positioned, or uses another table display is omitted with `HtmlRenderTableValueUnsupported`; in-flow inline and block generated content on those boxes participates in layout, as described above. CSS-only column boxes, `display: contents` within a table boundary and orphan internal table boxes inside inline flow receive an approximation diagnostic. Additional captions receive an omission diagnostic. `ThrowIfLoss` rejects these losses.

Floated tables retain row breaks and repetition metadata through anonymous, inline and list wrappers. The items of flex and grid rows are divided between pages independently, also in wrapped, reversed, aligned, spanning and nested rows. Each item reserves space for its own repeated header and footer; the shorter flow stops repeating when it ends, and following content stays after its final row. Stretched neighbors extend to the end of the row. Automatic heights, minimum heights and aspect ratios grow by the repeated groups, up to a maximum height; a fixed height stays as it is, and taller content continues below it. A table alone in its grid or flex row repeats its groups as in block flow. PDF, PNG and SVG consume the same paged scene.

An absolutely positioned box that is taller than its page continues on the next pages. It breaks between lines and rows, repeats table headers and follows page breaks inside it, while the text around it stays in place. Whole lines move at a page edge or at the edge of a clipped box. A viewport-fixed box paints on every page and does not continue. Columns inside a positioned box balance on each page. A box can be positioned against a table with its captions, a row group or a row, and a box of a repeated header appears with it on every page.

A positioned box inside columns counts for their balanced height and continues in the next columns, and on the next pages when it is longer than all of them. It repeats table headers and footers in each column, keeps fitting content together and follows the column and page breaks inside it, while the text around it stays in place. In columns with a fixed height, a box that needs more columns continues in further columns beside them. Columns that lie outside the page are not printed, and the document reports `HtmlRenderMultiColumnValueUnsupported`.

The header and footer of a table that stands directly in columns repeat at the top and bottom of each column when each takes at most a quarter of its height.

A column break inside a float moves the rest of the float to the top of the next column, and the text beside it goes on in its own column. Floats with a fixed height or inside another float keep one break for the float and its text.

Forced breaks before or after a grid or flex item start its whole row on a new page. A break inside an item moves the rest of that item to the next page, and the items beside it continue. `break-before` and `break-after: avoid` keep neighboring rows together. A grid or flex row on `body` uses the same rules, but its children are stacked when the arrangement would drop a forced break or a repeated table group, or when it uses named pages, page sizes that differ, or generated images.

Items keep the width that they have on the first page of their row, also when the next pages are wider or narrower. Rows inside a box of fixed height and rows inside columns are divided in the same way, where columns end as well as pages. Columns in a row continue on each page beside the other items, and the rows of a subgrid stay aligned with those beside them. Vertical text, named pages inside items, page breaks in a clipped box of fixed height, and page breaks or breaks around items in columns use places that all items share, and source groups may remain unrepeated there. When a document needs more layouts than `MaxLayoutOperations` allows, its later rows are divided at shared places too, with a warning. Repeated headers and footers share the opacity, transforms and paint clipping around their table. A transform moves each page's part of a table together with its repeated groups; a line that the move takes past the page edge goes whole to the page that shows most of it. Fragmentation reports groups that cannot be repeated with `HtmlRenderTableHeaderRepeatSuppressed` or `HtmlRenderTableFooterRepeatSuppressed`, which `ThrowIfLoss` rejects.

Collapsed tables resolve competing cell, row, row-group, column, column-group and table edges before measurement. Cells use half of each winning border for intrinsic widths, heights, content placement and percentage bases; the table reserves the outside halves. Table padding is ignored in this model. Column width hints exclude column padding and borders, and row or column rules do not cross a spanning cell's interior. Repeated headers and footers reserve the outside half borders and paint shared rules over cell backgrounds.

Ordinary table continuations retain source cell insets when page height changes. Reusable headers retain their source border winners independently of the resumed body. At a legal row cut, the outgoing fragment clips a grid rule at its centerline; the next fragment retains the complete starting rule, including both components of a double border.

Plain opaque, auto-height table backgrounds and their own solid separate-border sides continue through unused space at safe row cuts; row-group, row and cell paint stays above the table color. See the [paged table paint contract and its limits](../Sources/OfficeIMO.Html.Pdf/PDF.md#data-driven-reports-and-long-tables). Decorated or translucent fragment backgrounds, complex border junctions, three-dimensional shading and raster edge coverage can still differ from browser output. Replaced images and controls with an internal table display value use inline boxes inside anonymous cells, retaining their own borders and outlines.

Plain opaque, auto-height rectangular block backgrounds and solid side borders also continue through unused space at safe page and column cuts with `box-decoration-break:slice`. Opening and closing borders retain their source edges. Rounded corners, shadows and background images of static auto-height boxes continue the same way, and the borders and background of a box around a table continue beside its repeated headers and footers.

With `box-decoration-break:clone`, every page and column part of a block has its own borders, padding, background, rounded corners and shadow, and its lines leave room for them. A page or column without room for the repeated edges divides the box without them. A `clip-path` applies to the unbroken box with `slice` and to each part with `clone`, as CSS Fragmentation defines; Edge restarts the shape on each page for both. A spanning heading inside a clipped column box divides the box the same way: the shape continues across the parts with `slice`, and the heading itself is not clipped, as in Edge. An outline surrounds every part with either value.

Authored table widths honor `box-sizing` and horizontal auto margins. Native HTML tables default to border-box sizing in both style modes; flex and grid allocations apply padding, borders and maximum widths once. Absolute table, row, and cell heights are minimums. Extra table height goes to the body, in proportion to the content of its automatic row groups and rows, and is retained when pagination reflows a continuation. Headers and footers share it only in tables without a body. Row-group heights are minimums that their rows fill. A cell spanning rows that need more height for it enlarges the automatic rows in proportion to their content. Cell `vertical-align: top`, `middle`, and `bottom` uses the final row or rowspan height, except that content starts at the top of a cell taller than a page. Browser style mode supplies middle alignment inherited through row groups and rows; authored values and CSS-wide resets override those defaults. RTL tables place the first logical column on the right while preserving source text and tagged-PDF order. Authored zero padding overrides the cell defaults.

With a definite table height, percentage row groups take shares of the height available after table padding, borders and spacing. Percentage rows and single-row cells take shares of their row group. The larger row or cell request applies, while content and absolute height minimums remain intact. Cell padding and borders fit inside the percentage share. Auto rows receive the remaining height; when every row has a specified share, the shares scale to fill the group. For example, a 200px table with 25% and 75% rows allocates 50px and 150px. If the first row needs 80px for its content, the rows receive 80px and 120px. A table whose height resolves to auto keeps auto sizing. Width and height calculations mixing percentages with nonzero lengths on internal table boxes behave as auto; pure calculated percentages and calculations whose length terms cancel to zero retain their percentage shares. As in browsers, percentage heights of cells that span rows have no effect, and row shares beyond 100% are cut off.

Ordinary horizontal block and inline-block descendants in non-anonymous cells, including cells that span rows, resolve percentage `height`, `min-height` and `max-height` against the final cell content height when the table or cell has a definite height. Nested percentage-height chains, inline and `display:contents` wrappers, ordinary generated text boxes, CSS variables, calculated lengths and logical block-size aliases use the same basis. Non-replaced inline and `display:contents` wrappers preserve the containing-height basis during initial cell layout too, including image sizing against an absolute cell height. Their authored heights do not make an auto-height cell definite; an actual inline-block retains its independent height basis. Content and absolute minima are measured before this final sizing pass; padding and borders are deducted once. A `height:100%` status block therefore fills its final cell without expanding the row for the percentage alone. Consequential percentage content in anonymous cells or specialized formatting contexts uses a source/property approximation reported as `HtmlRenderTableValueUnsupported`. Auto or invalid values, internal-table calculations that compute to auto, and genuinely indefinite percentages retain auto sizing. `ThrowIfLoss` rejects the diagnosed approximations. General browser-relative row compression and mixed-font baselines remain outside this qualified subset.

Continuous, ordinary horizontal `column-fill:auto` regions fill sequentially at the measured column width. An indefinite region uses the height of its longest authored forced run; without forced boundaries, its content stays in the first column. A maximum height can advance content into additional columns. Minimum height and content-box or border-box insets retain their normal sizing rules. Balanced filling keeps its separate content distribution.

A full-width `column-span:all` block separates column sets. Spanners can be direct children or descendants through ordinary block, inline and `display:contents` ancestors in the same formatting context. Source fragments keep the original selectors, inherited styles, generated content, links and semantic identities; slice decorations and navigation anchors occur at their owning edges. Independent formatting contexts and transformed containing blocks stop descendant extraction. Every set before a spanner balances, while the final set follows `column-fill`. Sets share the owner's declared or maximum content height: preceding sets and spanners consume that height before the final set is sized. Ordinary column forces and keeps apply within each set; an edge force next to a spanner does not invent an empty column. Leading, adjacent and trailing spanners add no empty-set height.

Ordinary source ancestors consume authored `height`, `min-height`, `max-height` and `aspect-ratio` once across their fragments, retaining the original percentage-height basis. Absolute descendants retain their containing block and appear once at their source-owned position. Ancestor opacity is composed over its source fragments; `display:contents` creates no opacity group. Native-browser paint can differ where ancestor opacity covers an extracted spanner and in column-rule extents at fragmented spanners.

In paged output, ordinary non-spanning auto-fill regions with visible overflow fill the available columns on each physical page. Layout uses the space remaining where the region starts, then fresh page bodies. Auto-height sets retain unused column height before following content; authored heights retain their blank tail. Ordinary flex and grid containers preserve the column items' measured allocation, including blank intervals after projected content. Percentage-height descendants retain the used flex/grid height basis. Paragraph constraints and atomic content can defer a complete set when neither partial column fits. Source text, links and destinations use the same paged scene for PDF and image export.

The ordinary final auto-fill set after spanners uses the same physical page bands, starting with the space left after the preceding sets and spanners. Eligible ordinary horizontal regions with auto or balanced filling use the shared page planner for a spanner's own page controls, fitting keeps, internal page breaks and natural paragraph fragmentation. At an ordinary sibling boundary before or after the column owner, authored page breaks, named-page changes and page-side requests share one transition. Distinct empty spanners retain their separate page transitions; adjacent before/after declarations at one source boundary share a transition. Terminal auto-fill columns start at the resulting physical page position, including space consumed by widows, orphans or forced breaks. Advancing into another column consumes the full available band before following content. A padded fixed-height owner retains its authored blank tail. Earlier sets retain their source balancing across physical page cuts.

At document entry, an empty leading spanner with ordinary `page` breaks before and after it does not add a page. A blank page between distinct empty boundaries does not borrow paint from a following spanner, including a collapsed table. The [bounded page-control evidence](../Build/Project/Evidence/2026-09-30/html-master-convergence/balanced-spanner-page-controls-20261019.json) records the qualified examples and remaining browser differences in page-side selection, forced or kept spanner placement, and screen-media table layout.

An authored height limits the final physical band. Additional columns overflow inline in that band, including when the owner occupies exactly one page. A maximum height constrains normal flow without discarding visible overflow paint. Following content retains its normal-flow position even when it overlaps that overflow. Visible overflow from finite-height ordinary blocks continues through the same column layout in paged, continuous and snapshot output without expanding their normal-flow advance. Ordinary column owners use the same finite-band and paint-extent rules; measured flex/grid allocations and reserved column notes or figures retain their separate continuation contracts.

In physical page bands, column rules extend through that band's allocated column height and appear between adjacent occupied columns. Extra inline columns in the final band do not add rules to earlier pages, and a single-column continuation has no rule.

Balanced spanning sets that overflow the requested columns across physical pages retain an approximation for overflowing paint and following flow. For example, a short maximum-height owner can finish in normal flow before its overflow finishes painting. This combination reports `HtmlRenderMultiColumnValueUnsupported`; `ThrowIfLoss` rejects it.

Ordinary horizontal column content honors `break-before:column` and `break-after:column` at sibling boundaries, including propagation through ordinary decorated wrappers. A boundary authored on both sides advances once; distinct empty siblings retain distinct boundaries. A first-child before value or last-child after value alone does not add an empty column. Balanced filling respects forced runs even when they require more columns than requested.

`avoid-column` keeps fitting content together in columns; `avoid-page` does not impose a column keep, while `avoid` applies to both fragmentation types. Boundary keeps carry the preceding paragraph's final substantive fragment with the following content. An oversized column keep starts in a fresh column before relaxing to make progress. Forced column boundaries override keeps. A paragraph that moves to another column loses its top margin at an unforced break and keeps it after a forced one. Column break values outside a column context do not create page breaks or mask authored table-row page breaks.

In paged output, `break-before` and `break-after` with a page value inside column content end the column set on that page and continue it on the next one, or on the next left or right page. Columns before such a break fill in order instead of balancing. Edge ignores page breaks inside column content, except on spanning headings. Page and column breaks also work in columns inside floats, flex items and grid items.

Columns directly in the flow of other columns fill the rest of the column they start in and continue at the top of each following one, up to four levels deep. Nested columns with an authored or maximum height, clipped overflow or a transform, and those inside a flex, grid or table box or between spanning headings, keep one unbroken layout that the outer columns divide. Column and page breaks in such sets are reported as `HtmlRenderMultiColumnValueUnsupported`.

Short fixed-height sets retain inline overflow columns; physical page bounds can clip that overflow. Changing page geometry or reserved body space, and vertical alignment that can move a region as its height changes, retain source layout with `HtmlRenderPagePseudoGeometryPending`. Page controls on ineligible spanner hosts, and column breaks on table rows or on flex and grid items inside columns, retain an approximation reported as `HtmlRenderMultiColumnValueUnsupported`; `ThrowIfLoss` rejects it. A `clip-path` on an inline ancestor of a column spanner is unsupported: the ancestor retains its original flow with the same diagnostic. Tall column notes and figures, and broader flex/grid intrinsic block sizing remain outside this qualification.

Horizontal, normal-flow block and inline-block boxes support `min-content`, `max-content`, `fit-content` and `fit-content(<length>)` for `width`, `min-width` and `max-width`, including logical inline-size aliases. Measurements preserve styled text, atomic inline content and nested ordinary-box constraints. A cyclic descendant percentage is indefinite during intrinsic measurement; definite minimum and maximum constraints still apply. Cyclic margin and padding percentages resolve against zero while retaining absolute terms, including negative margins. Keyword widths measure content-box edges regardless of `box-sizing`; the argument of `fit-content()` follows the authored box sizing. Minimum widths take precedence over conflicting maximum widths, and auto margins use the resolved width.

In ordinary horizontal flow, non-replaced inline and `display:contents` wrappers preserve the enclosing block's content-height basis. Their authored heights do not establish a new containing block. Percentage-height images use that basis during intrinsic measurement and final layout, so a shrink-to-fit wrapper and its following content agree with the image's used width. An actual block or inline-block, including a blockified flex/grid item, retains its own height basis; an indefinite height stays indefinite.

HTML semantic font defaults participate in computed styles before descendants inherit them. `<em>`, `<i>`, `<cite>`, `<dfn>`, `<var>` and `<address>` use italic; `<b>` and `<strong>` use relative `bolder` weight; headings and table headers use bold. Author CSS, including explicit inheritance, initial resets and cascade rollback, retains its meaning. Rendering, inline SVG and editable rich-text consumers use the resulting font state.

The configured default font is retained before measurement when installed-font fallback is permitted. Regular, bold and italic requests select their physical faces; caller-supplied faces keep ownership. Raw display-list, PDF and paged image routes can therefore share the same font programs and advances. To make output independent of installed fonts, disable `SystemFontFallback` and register complete font bytes. A visible raw run measured without a selected program reports `HtmlRenderFontMetricsEstimated`; `ThrowIfLoss` rejects that approximation. Generated markers and missing-image alternative text follow the same default discovery, and later iframe fonts cannot erase an earlier estimate.

For ordinary horizontal text, missing CSS line height and `line-height: normal` use the selected face's ascent, descent and line gap. Mixed sizes and empty inline struts contribute to the same line box, including inside table cells. Authored numeric, length and percentage line heights keep their own CSS rules. Explicitly set `DefaultLineHeight` to retain a fixed fallback multiplier; leaving it unset uses font metrics when available and the 1.2 multiplier otherwise. Browser style mode gives tables no default outer margin; document style mode retains its spacing defaults.

A `fieldset` has the two-tone border that browsers give it, and its first `legend` stands in the top border, which stays open behind the text. The legend takes the width of its text unless it has a width, and `margin`, `text-align` on a full-width legend and the `align` attribute place it. Floating and absolutely positioned legends, further legends and the legends of fieldsets with vertical text are ordinary content.

Generated page-margin text uses the same leading and selected-face baseline rules. Zero and subpixel pen advances keep their measured intrinsic width; outline export retains the selected glyph geometry without imposing a one-pixel advance. Text that needs shaping also uses ordinary inline font fallback, bidi and retained glyphs: their measured advances size the box, and wrapping preserves complete source clusters. Margin declarations honor `line-height`, including the `font` shorthand's value and reset behavior. Wrapped headers and footers retain their complete scene text, align each measured line once, and keep glyph-paint frames independent of short or zero line advances. Reserved-height overflow and shared text-layout truncation produce omission diagnostics. Captured running elements retain their own styles. Clipped running-element paint also reports an omission; unused frame overflow alone does not.

Generated margin text inherits typography from its matching `@page` context, which inherits from `html`. Body styles do not supply that parent. Page and margin declarations cascade independently: a local margin declaration overrides an inherited value even when the parent used `!important`. Font family, size, weight, style, stretch, color and line height use the ordinary CSS owners, including resets, relative sizes, layers and custom properties. Inherited percentage and length line heights keep their computed length; unitless leading scales with the receiving font. `rem` refers to the document root. Omitted text alignment keeps the margin position's default; explicit inheritance selects the page alignment.

Margin boxes support lengths, percentages, `min-content`, `max-content`, `fit-content` and `fit-content(...)` for `width`, `height` and their `min-` and `max-` limits. Physical margins accept signed lengths, percentages and `auto`. Padding, every border style and rounded corners are also supported. Automatic widths use intrinsic content; the centre box stays centred while edge boxes share space. Padding and borders contribute once to the outer box, and text and running elements use its inner content frame. An empty string still generates a box and retains its border; `content:none` removes it. Container units keep the [configured print-paper fallback](../Sources/OfficeIMO.Html.Pdf/PDF.md#fonts-and-text-shaping). Page counters and running strings resolve before sizing, and overflow retains typed diagnostics.

All sixteen physical margin positions use the box model. Side boxes resolve their widths against the left or right margin, then allocate automatic heights from content measured at that width. A middle box stays centred between unequal top and bottom content. Corner boxes resolve both dimensions against their margin intersection. Numeric min/max dimensions, signed and automatic margins, padding, borders, `border-radius` and secured background layers share the ordinary owners. Over-constrained fixed axes preserve the body-facing margin. Overlapping boxes use the clockwise default painting order, and `z-index` changes it without a `position`. A box with a negative `z-index` paints behind the page content and above the page and root backgrounds. Page-margin text, images and running content do not widen the body for automatic print fitting; genuine body overflow retains its fitting behavior. Side top, middle and bottom positions default to matching vertical alignment; corners vertically centre and align text towards the body. Authored `top`, `middle`, `bottom` and independent-cell `baseline` alignment follow the generated cascade, including CSS-wide values. The [side and corner qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-side-corner-20261023.json) separates owned artifact agreement from native appearance.

`box-sizing:content-box` is the default. `border-box` includes padding and borders in numeric width, height and min/max constraints; content dimensions floor at zero when those edges exceed the authored size. Intrinsic width keywords still measure content. The property uses the generated context cascade and requires explicit `inherit` to select the page context's value. The [box-sizing qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-box-sizing-20261022.json) records shared PDF/image agreement and bounded Edge comparisons. The same-input page-context custom-property case retains a native difference; its explicit-value control agrees.

The intrinsic keywords use the same measured text or running-element content as automatic sizing, including final page counters and hard line breaks. `fit-content` clamps the available content width between the measured minimum and maximum. Minimum constraints win a conflicting maximum. The [intrinsic-width qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-intrinsic-widths-20261022.json) records the bounded source, package and same-font Edge observations.

Intrinsic heights use content laid out at the final assigned inner width: wrapped text, authored hard lines and final counters supply its line advances, and captured running elements supply their relaid-out height. These block-axis keywords retain content edges under either box sizing, with padding and borders added once. Keyword minimum and maximum constraints use the same numeric height equation and minimum precedence. Zero-size text retains authored line advances and paints no glyphs. The [intrinsic-height qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-intrinsic-heights-20261022.json) records bounded same-font Edge comparisons and shared PDF/image output; running-element and final-counter controls remain source-only.

Automatic height fills the reserved strip after vertical margins, padding and borders. Height constraints apply before vertical auto margins are resolved. A fixed over-constrained top box retains its bottom margin; a bottom box retains its top margin. Horizontal auto margins resolve to zero. Other horizontal margins participate in the allocated outer width, with text and decorations positioned inside the border frame. Percentage edges use the corresponding dimension of the margin strip. Negative margins retain their signed placement; content and border dimensions remain nonnegative. The [authored height and margin qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-heights-margins-20261022.json) records the bounded native, source and package observations.

Solid `background-color` and color-only `background` shorthands paint behind the border and content of generated margin boxes. Colors use the ordinary cascade, including alpha, `currentColor`, variables and CSS-wide resets. Backgrounds default to transparent; explicit `inherit` selects the page context. `background-clip` uses the final image layer’s recycled border-, padding- or content-box clip, through the ordinary paint owner. Empty strings retain paint, while `content:none` and zero-area boxes paint none. The [solid background qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-backgrounds-20261023.json) records bounded Edge comparisons and shared PDF/image output, including rasterisation and alpha limits.

Image layers load through the secured resource pipeline and use ordinary background positioning, sizing, repeat, origin and clip rules. Linear, radial and conic gradients, including their repeating forms, use the shared bounded gradient painter. Layer, stop and tile budgets retain typed diagnostics. Gradient images resolve authored lengths, percentages and math against a concrete rectangular tile. Initial auto axes fill the corresponding positioning-area dimension; gradients have no intrinsic aspect ratio, so `contain` and `cover` fill that area. A later single-axis `round` adjustment scales an opposing auto axis to preserve the concrete tile’s resolved ratio. Position percentages and edge offsets use the space remaining after tile sizing. `repeat`, `no-repeat`, `space`, `round` and two-axis combinations share URL image placement and operation-wide tile accounting. A zero tile axis paints nothing; the outer background clip supplies rounded corners. The [gradient image geometry qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/gradient-image-geometry-20261023.json) covers ordinary boxes, tables and horizontal margin boxes; the [page-margin image qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-background-images-20261023.json) retains the secured-resource and page-context controls.

Native comparisons retain differences in page-context variables and `rem` lengths, raster and conic transitions, image edges and some line boundaries. With `box-decoration-break:slice`, backgrounds retain the positioning origin of the unbroken box; the qualified case with a 2px border and padding-box origin differs from Edge's continuation raster phase. These comparisons remain unmatched, and output receives no compensating phase shift. SVG artifact observations do not establish standalone SVG raster agreement.

`writing-mode` and `text-orientation` apply to generated margin text and are inherited from `@page` and `html`, so headers of a vertical document are vertical too unless they set `horizontal-tb`. Lines then run along the height of the box: content-based heights measure the text, the number of lines decides content-based widths, `text-align` moves the text along the height, and `vertical-align` places the lines across the width, starting at the side of the first line. Running elements keep the writing mode of their own content.

`letter-spacing`, `word-spacing`, `text-transform`, `white-space`, `text-wrap` and `direction` apply to generated margin text and are inherited in the same way. `text-align: start` and `end` follow the direction. Without a `white-space` declaration on the margin box, its page or `html`, the text keeps its spaces and the line breaks written as `\A`; `white-space: normal` collapses them.

Up to three boxes share each side of the page, and every box stays inside its own minimum and maximum after the others have taken their share. A minimum wins over a smaller maximum. Chromium ignores these limits along the side of the page. A word that is longer than its box breaks at the edge, where browsers let it run over the page content.

The [page-margin geometry qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-geometry-20261021.json) separates owned PDF/image agreement from same-font Edge observations. Edge differs when boxes compete under min/max constraints and in percentage-padding text placement; those cases remain outside native agreement. Zero-height content is clipped with an omission diagnostic where Edge can still paint text.

Ordinary horizontal block flow retains signed top and bottom margins, including when a block's net advance is negative. Following content can move above that block's start while its visible paint retains its own clipping and pagination extent. Full-page image height includes retained visible overflow. With constant page geometry and reserved body space, visible overflow from ordinary fixed-height blocks continues across pages independently of following content. Effective maximum heights and aspect-ratio allocations use the same owner. Paragraph keeps, widows and orphans, collapsed margins, text and links retain their source ownership. Fragment gaps count toward the authored height. Eligible solid paragraph backgrounds fill the outgoing fragment to the page edge.

Nested ordinary blocks paginate their visible overflow independently while following siblings retain their normal-flow positions. Auto-height and transparent `display:contents` wrappers preserve that behavior. A fitting `break-inside:avoid` box moves as one unit. Authored `break-before:avoid` and `break-after:avoid` keep adjacent siblings together, including when the kept range begins partway through an ancestor. Descendants use the resulting physical page origin; authored collapsed margins remain separate from inserted page spacing.

Within this ordinary subset, internal `break-before:page` and `break-after:page` use the shared page planner. A before break moves content inside the box while following siblings retain the box's authored allocation. An after break also advances following flow to its realized page boundary, including through constrained ancestors and zero-height owners. Visible overflow remains intact when following content moves, including at the box's final after break.

A before and after declaration at the same sibling boundary advance once. At the start of a constrained source, adjacent empty blocks share one page advance before the first content. Distinct empty siblings after real content retain separate boundaries and can produce blank pages. A first-child before declaration alone does not add an empty page. The [forced-break evidence](../Build/Project/Evidence/2026-09-30/html-master-convergence/constrained-forced-break-fragmentation-20261019.json) records the qualified source and output boundaries.

Specialized formatting contexts, positioned or transformed sources, internal `left`/`right` or named-page transitions, forced fragments of unsplittable content, repeated groups and changing page bands retain their existing fragmentation limits. Leading page-side controls retain the outer paginator's initial-page policy; they do not establish browser-equivalent initial-page parity. Unqualified independent overflow pagination reports `HtmlRenderConstrainedOverflowPaginationPending`; `ThrowIfLoss` rejects that approximation. Authored `overflow:hidden` and `clip` retain their clipping; hidden content does not create extra pages. Oversized clipped owners and exact browser appearance of clipped fragments remain outside this qualification.

Ordinary horizontal LTR inline margins, padding and borders participate in intrinsic contributions and line placement. Signed margins affect the advance without producing negative paint widths. Token fitting includes opening and closing edges; wrapping, emergency breaks, tabs and ellipsis use the same advances. With `box-decoration-break:slice`, only the first and last fragments consume the outer edges. With `clone`, each fragment consumes its own padding and borders. Empty decorated spans retain their box advances.

Ordinary words retain their text adjacency across inline style changes, including superscripts. A joined word moves together after preceding text, or overflows an empty line when normal wrapping supplies no break. Fitting includes empty inline box edges and available manual or automatic hyphenation prefixes, including the inserted hyphen glyph and applicable character and consecutive-line limits. Authored spaces, explicit breaks, preferred text breaks and emergency wrapping retain their respective policies. Float exclusion bands and `::first-line` styling use the same word boundaries, also together. Repeated `overflow-wrap` and `word-break` declarations retain source order, importance and valid-value filtering.

Legacy HTML `<nobr>` keeps its inline content together, including superscripts and text with different fonts, and contributes the whole range to minimum-content width. A nested `<wbr>` supplies a break opportunity. Author `white-space` declarations can override these defaults; explicit inheritance and resets retain their CSS meaning. For new content, use CSS `white-space: nowrap`.

Horizontal lines containing ordinary same-face empty inline-blocks retain the surrounding font strut and the inline-block's bottom-edge baseline. Empty inline wrappers and `nowrap` scopes contribute their struts without creating content or a line on their own. The shared metrics apply before fitting around floats and placing following lines. Mixed-face, replaced-element, content-derived and vertical baselines retain separate qualification limits.

Backgrounds and borders on ordinary same-face horizontal LTR inline text and empty boxes follow the selected font box and its text or strut baseline, including lines shorter than the font size. A tall empty inline-block inside a span retains its own height without stretching the span's decoration to that height. Visible ancestor decoration remains when descendants hide their text or atomic content, and when a leader has no drawable width; each owner follows its own visibility. Generated leaders, mixed faces, bidi, vertical writing, displaced text and replaced elements retain their specialized paint routes and qualification limits. Font metrics and rasterizer edge coverage can differ from browser output.

Intrinsic heights, percentage `fit-content()` arguments, and widths on replaced, table, flex/grid, positioned, floated, pseudo, root, vertical, column or containment boxes remain outside this subset. Ordinary boxes with replaced elements, specialized formatting descendants, percentage inline insets or decorated RTL descendants retain the fallback. Applicable dimensions report `HtmlRenderIntrinsicSizeUnsupported` when they fall back to auto sizing or omit a minimum or maximum constraint. `ThrowIfLoss` rejects that approximation. These declarations do not size ordinary non-replaced inline or `display:contents` boxes and do not report this loss. Intrinsic grid-track sizing has a separate supported contract. Broader inline font-box and atomic-baseline appearance requires separate qualification.

The body inherits the document element's computed typography and custom properties, including during page continuations. Authored body overrides retain their CSS meaning. Explicit body margins, padding, and borders participate in layout and painting. A body background propagated to the canvas is painted once; when the HTML element supplies the canvas background, the body retains its own background box. Overflow propagated from the body clips at the viewport; body-local clipping remains active when the HTML element owns viewport overflow.

Block elements inside inline wrappers, including maps and links, retain their block boxes. Surrounding inline text continues before and after the block, while borders, padding, adjoining margins, ancestor opacity, and explicit page breaks remain in the shared scene used by HTML and EPUB image exports.

Visibility follows the active CSS media and computed `display`. The `hidden` attribute supplies a `display:none` default that author CSS can override, including print rules that reveal report sections. Hidden inline breaks and table cells do not participate in layout. CSS `initial`, `unset`, `inherit`, and cascade reversion retain their distinct display behavior.

Text-decoration shorthands retain underline, overline and strike-through style and
color with explicit thickness, for example `text-decoration: underline 0.05em dashed gray`.
Thickness participates in shorthand resets, declaration order, explicit inheritance
and custom-property substitution. Ordinary horizontal text paints explicit thickness
and `text-underline-offset` with shared vector geometry; overline is also painted.
Same-size in-flow inline descendants and anonymous flex text retain the ancestor's
band and color. Automatic underlines have the thickness and position that browsers
print, also in superscripts, right-to-left text and larger or smaller descendants, and
leave gaps around descenders unless `text-decoration-skip-ink` is `none`, and around ideographs when it is `all`. `display:contents` forwards ancestor bands without originating its
own, and ancestor decoration stops at absolute, fixed and floated descendants.
Explicit lengths with from-font metrics, vertical text, form controls, special
positioning, shadows, mixed-size overlines and line-throughs, independently decorated
descendants, non-solid pattern geometry, and continuity across descendant inline
margins, borders and padding report `HtmlRenderTextDecorationThicknessApproximated`.
Specialized text retains automatic underline/strike paint and reports
`HtmlRenderTextDecorationLineUnsupported` when overline is omitted. Descendant
`text-decoration:none` preserves an ancestor band without adding an approximation.

In ordinary horizontal flow, `::first-letter` selects its original in-flow letter
before suppressing text at `font-size:0`, including generated `::before` text.
A font size that resolves above zero restores only the selected fragment; the
remaining zero-size text stays suppressed. Font and color properties not overridden
by the pseudo-element retain the selected descendant's values, including the bold or
italics of an inline element. Inline elements in the first line, and the first letter,
inherit from `::first-line`, and their own declarations win over it. Intrinsic min/max
sizing measures the same restored content used by the shared scene and PDF output.

A `::first-letter` with `float:left` or `float:right` becomes a drop cap: the letter gets
its own shrink-to-fit box with its margins, borders, padding and background, and the
first lines start at the top of the paragraph and wrap beside it. At a page break the
letter stays with its first lines, so the start of the paragraph moves to the next page
instead of the letter alone.

Supported inline SVG font and paint presentation attributes participate in the CSS cascade before layout. A label's `font-family`, `font-size` and `font-weight` attributes can override inherited HTML fonts, while author CSS and inline declarations retain their cascade priority. Relative font weights resolve once before inheritance, and nested text adds a baseline shift only when that element declares one.

An authored `<details>` disclosure without `open` renders its first `<summary>` and hides its remaining content. Hidden disclosure content does not size table columns, flex/grid tracks or shrink-to-fit boxes, consume image resources, advance generated counters or footnote numbering, or contribute PDF bookmarks. Adding `open` includes the body; a closed outer disclosure also hides nested disclosures. For a complete report export, prepare script-free HTML with the intended disclosures explicitly open and all required sections and dataset rows materialized. The static renderer does not execute `beforeprint` handlers.

CSS corner radii scale proportionally to fit the used box before creating rounded shapes and clips. Fractional dimensions and narrow form-control tracks retain rounded geometry within the shared drawing bounds.

HTML `<button>` descendants retain their own fonts, visibility and block, flex or grid layout in static image and PDF output. Buttons with normal-flow child content center that content vertically when their height leaves spare space; authored flex and grid alignment controls those layouts. Automatic inline-block widths measure styled descendants, including their padding and borders, so larger child text reserves its own space. Hidden buttons follow the same display rules as other elements.

Superscript and subscript resolve their font size once in the shared layout scene,
including nested scripts. Authored font sizes remain effective. Font-relative
`vertical-align` lengths use the element's resolved font size; percentages use its
computed line height. Generated footnote calls default to 70% of the surrounding
font size before resolving these dependent values. Keyword baseline shifts use
bounded offsets; mixed-font line boxes and browser-relative baseline fidelity remain
limited.

Horizontal text-only lines combine each run's selected-face ascent and descent,
half-leading and resolved vertical offset when advancing following content,
including beside floats. Mixed sizes retain the paragraph paint anchor and lift it
by any extra top extent. Font-metric rounding, keyword shifts, mixed faces and
atomic baselines retain their browser-relative qualification limits.

The PDF adapter paints the scene's resolved size and vertical offset. Logical
replacement text owns its painted content once, so independent PDF text extraction
does not repeat the visible glyphs alongside their replacement. Page image exports
retain the same scene geometry and page count; font rasterization can differ between
viewers.
`OfficeImageExportOptions.MaxRasterPixels` limits HTML raster export,
including intermediate effect surfaces. `HtmlPdfExportOptions.MaxRasterPixels`
also applies to managed raster fallback during PDF conversion. Encoded-byte
limits remain separate.

Pictures are converted to sRGB from their embedded ICC profile, or from the gamma and chromaticities of a PNG without one.

The same managed path renders inline or block Presentation MathML as vector content. Fractions, roots, scripts, limits, fences, matrices, enclosures, and annotations retain logical text in the shared scene and searchable PDF output. Tagged PDF output retains a Formula container and its accessible description, including transformed and vertical equations. Unsupported structures use a diagnosed child-content fallback.

MathML roots default to `font-family: math` with regular weight and style, while
inheriting the surrounding font size. Supply a face named `math`, or a supported
mathematical family such as `STIX Two Math`, through `HtmlRenderOptions.Fonts` for
predictable output. When `SystemFontFallback` is enabled, the renderer can
load supported installed mathematical TrueType or CFF faces within the existing
font-source, decoded-byte and cancellation limits. SVG foreign-object viewports share
the parent operation's resource-byte and resource-count budgets, including decoded
fonts, without invoking external resolvers. Installed families vary by host;
an unavailable face produces a diagnostic and follows the font fallback path.
HTML-to-PDF also applies `HtmlPdfExportOptions.PdfOptions.ResourcePolicy`: the balanced PDF policy
permits renderer-selected mathematical families and installed fonts named by the document.
`PdfResourcePolicy.CreateLibraryFontDefault()` blocks document-named host fonts. Portable deterministic policy disables installed-font discovery; explicitly
supplied mathematical faces remain available.
Authored CSS overrides the defaults. To retain surrounding typography, use
`math { font-family: inherit; font-weight: inherit; font-style: inherit; }`.
Single-letter identifiers use `text-transform: math-auto` unless overridden by
MathML or CSS. Scoped static math fonts supply MATH constants for fraction geometry,
right/left script placement and scale, limits and bars through the shared Core renderer.
The managed static font readers supply designed radical, fence and large-operator
variants, bounded connector assemblies, italic correction, per-corner script
kerning and accent attachment. Explicit `stretchy="false"` and `largeop="false"`
retain natural operators. Direct operators in ordinary rows use the shared
finite form/spacing dictionary. Supported `form` values are `prefix`, `infix`,
and `postfix`. Independent `lspace`/`rspace` sides accept nonnegative `em`, `px`,
`%`, and unitless zero.
For example, `lspace="0" rspace="0.25em"` changes the two sides independently;
percentages scale each dictionary side. HTML keeps authored pixels in CSS-pixel
scene units. Unsupported side syntax and detected authored spacing in unqualified
embellished contexts produce `HtmlRenderMathMlContentUnsupported` approximation diagnostics.
Missing or unusable font records use deterministic fallback geometry. Variable
MATH metrics, complete operator dictionaries, embellished contexts, complete
matrix/stack typesetting and the full MathML attribute/CSS grammar remain outside
this subset. See the
[shared math contract](officeimo.core-guide.md#structured-math) for limits and
the caller's font-metric opt-out.

For documents that opt into `hyphens:auto`, the managed renderer selects embedded US English
(`lang="en-US"` or `en`) and reformed German (`lang="de-DE"`, `de`, `de-1996` or `de-DE-1996`)
patterns for each text run. Nested language attributes override the inherited language; an empty
or unsupported language produces no automatic breaks. Other regional English and German spelling
tags are unsupported. Pattern resources retain their source notices and use no external runtime.

Supply an application lexicon or callback to override the embedded patterns, including returning
no breaks. The same immutable lexicon can be shared with the PDF text engine:

```csharp
options.UseTextHyphenationLexicon(new OfficeTextHyphenationLexicon(new[] {
    "ty-pog-ra-phy",
    "de-ter-min-is-tic"
}));
```

The managed renderer also honors author soft hyphens and the bounded CSS controls `hyphenate-character`, `hyphenate-limit-chars`, `hyphenate-limit-lines`, `hyphenate-limit-last: always`, and `hyphenate-limit-zone`. Inserted hyphen glyphs do not replace the source word in logical text.

`text-indent` accepts positive and negative lengths, percentages, and supported
CSS length math. It affects the first formatted line, including wrapping beside
floats and right-to-left alignment. Inherited lengths retain the declaring
element's font context; percentages use the receiving block's inline size. Page
continuations do not restart the indent. Intrinsic widths include the first-line
indent once per paragraph, including table cells and captions. Percentage terms
contribute zero during intrinsic measurement; absolute terms in length math
remain. Nested blocks and atomic inline boxes measure their own paragraphs.
The `hanging` and `each-line` keywords
are not implemented and produce `TextIndentValueUnsupported` diagnostics.

Character-relative `ch` lengths use the rendered zero glyph's advance, including
scoped fonts and active OpenType features, in supported layout and paint values
and CSS length math. Letter and word spacing do not enlarge that measurement.
Inherited text spacing, explicit line heights, border spacing and text-shadow
offsets retain their computed lengths when a descendant changes font; unitless
line heights continue to scale with the descendant's font.

Horizontal block flow shares float exclusions across ordinary nested and sibling
blocks. Side-specific `clear` advances the following block; independent formatting
contexts fit beside a float or move below it when their width cannot fit. Block
backgrounds paint below floats, and normal text paints above them. Float paint
metadata survives page fragmentation without repeating its text label.

Floats follow the CSS placement order: a float never starts above an earlier one,
one that doesn't fit the current line waits for the next, and negative margins,
clearfix pseudo-elements and `<br clear>` work as in browsers. `align="left"` and
`align="right"` on images, tables and iframes float them, with `hspace` and
`vspace` around images. Gallery rows fill the rest of a page before continuing on
the next. A small float that doesn't fit there moves whole. A float taller than
half a page starts on the current page when it may break there, without
`break-inside: avoid` and with a safe break past the middle of the free space;
otherwise it moves whole too.
Splitting a small float and placement beside adjacent tables are not qualified.

## Optional bridges


Install only the bridge required by the application:

- `OfficeIMO.Html.Rtf` for semantic HTML/RTF conversion.
- `OfficeIMO.Mhtml` for MHT/MHTML archives and embedded MIME resources.
- `OfficeIMO.Email.Pdf` for email-body image rendering.
- `OfficeIMO.Html.Pdf` for PDF-to-HTML conversion.
- `OfficeIMO.Mhtml.Pdf` for MHTML/PDF conversion.

The public HTML/RTF and email rendering namespaces remain familiar; the package references now describe the actual cross-format capability.

## URL Policy


```csharp
var policy = HtmlUrlPolicy.CreateWebOnlyProfile();
string href = HtmlUrlPolicyEvaluator.ResolveUrl(
    "/docs/start.html",
    new Uri("https://example.com/"),
    policy);
```

## Parsing And Base URIs


```csharp
HtmlConversionDocument document = HtmlConversionDocument.Parse(
    html,
    new HtmlLoadOptions {
        BaseUri = new Uri("https://example.com/articles/")
    });
Uri? baseUri = document.BaseUri;
```

`HtmlConversionDocument.Load` and `LoadAsync` detect byte-order marks and HTML `meta charset` declarations. Pass the optional `Encoding` argument when transport metadata or application configuration is authoritative. CSS resources use their content-type charset, BOM, or `@charset`; textual data URIs use their declared `charset` and default to UTF-8.

## Trust and conversion limits


```csharp
var options = HtmlLoadOptions.UntrustedDefaults;
options.Limits.MaxInputCharacters = 2_000_000;
options.Limits.MaxHtmlNodes = 50_000;
options.Limits.MaxSelectorEvaluations = 1_000_000;

HtmlConversionDocument source = HtmlConversionDocument.Parse(html, options);
```

Default options use the untrusted URL policy with limits sized for long reports: up to 2,000,000 nodes, while paged rendering accepts 10,000 pages and 1,000,000 rows per table. `HtmlLoadOptions.UntrustedDefaults` keeps tight limits, including 100,000 nodes, for uploaded HTML. Both reject local-file navigation, do not fetch external resources by themselves, and apply one shared set of limits before adapters allocate native Office objects. Embedded `data:` resources remain available through the separate resource policy and are still subject to renderer or adapter byte budgets. Use `CreateTrustedProfile()` only when the caller controls the HTML and resource locations.

`HtmlConversionLimits` is the common source for parser and CSS complexity decisions. CSS byte volume, rules, declarations, inline lexical tokens, inline syntax nodes, nesting depth, selectors per rule, resolved selector characters, and selector evaluations have separate limits and stable diagnostics. Word forwards its compatibility limit properties to this object; Excel, PowerPoint, and OneNote use `HtmlImportLimits` for native artifact counts, image bytes, chart dimensions, table cells, and geometry. This keeps shared HTML decisions in `OfficeIMO.Html` while leaving format-specific constraints with the target model.

## Shared Diagnostics And Gallery Contracts


Renderer diagnostics carry `OfficeConversionLossKind` independently of severity.
Unsupported transforms and failed image resources remain loss-bearing even when
reported at informational severity. Both `LossPolicy = OfficeLossPolicy.Fail` and image
export `Policy.ThrowIfLoss` reject these cases. Harmless informational diagnostics
remain accepted.

Gallery JSON uses schema version `1.1`. Artifact `evidence` records observed page
geometry, loss diagnostics, and executed checks when the producer supplies them;
it is `null` for descriptors without those observations. The `expectations` array
contains caller declarations, marked `declared-not-executed`, and is separate from
the artifact checks.

```csharp
var report = new HtmlDiagnosticReport();
report.Add("OfficeIMO.Word.Html", "HtmlCommentSkipped", "Comment skipped");

var scenario = new HtmlCapabilityGalleryScenario(
    "quarterly-report",
    "Quarterly Report",
    "Word HTML",
    "HTML import, DOCX validation, and round-trip export proof");
```

`HtmlDiagnosticReport` and the capability-gallery contracts provide a common shape for HTML converters, PDF bridges, readers, tests, and documentation generators. Existing gallery producers can keep using `HtmlCapabilityGalleryResult.AddArtifact` and `Diagnostics.Add` while assembling a scenario. Constructing an `HtmlCapabilityGalleryManifest` takes a defensive, read-only snapshot; the sequence-based result constructor also creates a frozen snapshot directly.

Native adapters use `HtmlConversionResult<TArtifact>` when callers need conversion evidence. Each diagnostic has a stable code, severity, and `LossKind` (`Approximation`, `Omission`, or `Failure`). Convenience methods still return the native artifact directly; they throw `HtmlConversionException` when required semantic content is missing. Result methods retain the artifact and diagnostics so applications can decide how to handle the failure.

## Conversion Document And Normalized HTML


```csharp
var conversion = HtmlConversionDocument.Parse(html, new HtmlLoadOptions {
    Profile = HtmlConversionProfile.Document,
    Trust = HtmlInputTrust.Untrusted,
    BaseUri = new Uri("https://example.com/reports/"),
    UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile()
});

string normalized = conversion.NormalizedHtml;
var resources = conversion.ResourcePlan.GetSummary(HtmlResourceKind.Image);
var styles = conversion.StyleSummary;
```

`HtmlConversionDocument` is the shared conversion contract for OfficeIMO HTML workflows. It parses once and retains one source DOM. Adapter DOMs, logical structure, computed styles, resources, and normalized output are created lazily when requested, then reused. This avoids paying for visual analysis during a semantic-only conversion and avoids retaining multiple eager document copies.

Target packages accept this shared document while keeping target-specific conversion in their owning packages. The prepared DOM can be sent to Word, Markdown, RTF, Excel, PowerPoint, OneNote, PDF, PNG, JPEG, TIFF, SVG, and WebP without inventing adapter-specific parsing rules. Excel and PowerPoint default to their versioned semantic envelopes for round trips and expose generic import mode for ordinary HTML. OneNote imports ordinary document sections directly.

Reuse the same document for analysis too: `HtmlComputedStyleEngine.Compute(conversion)` and `HtmlRoundTripScorer.Compare(source, target)` accept retained conversion documents. Their string overloads enter through the same bounded parser, so low-level helpers do not create competing trust or limit defaults.

## One report, several output formats


Prepare the report once and reuse the same source document with the format adapters:

```csharp
using OfficeIMO.Html;

var report = HtmlConversionDocument.Load("service-review.html");
File.WriteAllText("service-review-copy.html", report.SourceHtml);
```

See the owning packages for [PDF export](../Sources/OfficeIMO.Html.Pdf/README.md#html-to-pdf), [editable Word output](../Sources/OfficeIMO.Word.Html/README.md#quick-start), and [typed Excel tables](../Sources/OfficeIMO.Excel.Html/README.md#typed-values-in-ordinary-report-tables). The [HTML support matrix](../Docs/officeimo.html-support-matrix.md) describes target coverage.

Run the complete [service review example](../Sources/OfficeIMO.Examples/Converters/Html/HtmlMultiFormatReport.cs) with `--multi-format-report`. Its [HTML source](../Sources/OfficeIMO.Examples/Converters/Html/Content/Reports/service-review.html) includes grouped rows, totals, leading-zero references, dates, approval values, links, and a second table. Report content stays in ordinary HTML; the adapters own conversion behavior.

Use `--report-source <path.html>` to run another source through the same example. The output index links all exported files and every preview page, and records conversion notes. Saved PDF previews are labelled separately from editable Word and Excel layouts. The [conversion consistency tool](../Build/ConversionConsistency/README.md) checks native exports with an independent PDF rasterizer, required content, and page geometry.

## Semantic IR and target preflight


```csharp
const string semanticHtml = """
    <h1>Quarterly checklist</h1>
    <ol start="3"><li>Publish report</li></ol>
    <input name="owner" value="Finance">
    """;

HtmlConversionDocument source = HtmlConversionDocument.Parse(semanticHtml);
HtmlSemanticDocument semantics = source.SemanticDocument;
HtmlConversionPreflight excel = source.AnalyzeFor(HtmlConversionTarget.Excel);

HtmlSemanticBlock list = semantics.Sections
    .SelectMany(section => section.Blocks)
    .First(block => block.List != null);
Console.WriteLine($"{list.List!.Kind}: start={list.List.Start}, reversed={list.List.IsReversed}");

HtmlSemanticFormControl control = semantics.Sections
    .SelectMany(section => section.Blocks)
    .First(block => block.FormControl != null)
    .FormControl!;
foreach (string value in control.Values) Console.WriteLine(value);

foreach (HtmlFeaturePreflightResult feature in excel.Features) {
    Console.WriteLine($"{feature.Feature}: {feature.Outcome} ({feature.OccurrenceCount})");
}
```

`HtmlSemanticDocument` is the single interpretation of sections, rich runs, nested lists, tables, links, forms, notes, resources, computed styles, and source locations. List state retains ordered, unordered, and definition kinds, effective start and reverse direction, and each item's effective or explicit ordinal. Form controls expose specification-normalized types, one or more selected values, checked/disabled/required/readonly state, and resolved form ownership. Generic Excel, PowerPoint, and OneNote importers consume this model instead of independently deciding what the same DOM means. `AnalyzeFor(target)` uses the executable target registry to report `Supported`, `Approximated`, or `Omitted` before artifact creation. Diagnostics carry source and target provenance so applications can map a warning back to both sides of a conversion.

The generated [HTML support matrix](../Docs/officeimo.html-support-matrix.md) is checked against those executable contracts in the test suite. Run `Build/Export-HtmlSupportMatrix.ps1 -Check` to verify it or omit `-Check` to regenerate it.

Applications can inspect the same versioned contract through `HtmlRenderCapabilityCatalog.ProfileManifests` and `HtmlRenderCapabilityCatalog.All`. A profile manifest pins its admitted providers, specifications, evidence, platforms, outputs, version, and promotion state. Each capability reports the stages where the claim applies, its exact feature subset, and separate coverage, handling, maturity, required or optional provider, specification, evidence, limitation, and diagnostic fields.

```csharp
HtmlCapabilityProfileManifest profile = HtmlRenderCapabilityCatalog.GetProfile(
    HtmlCapabilityProfileIds.StaticScreenV1);

HtmlRenderCapability grid = HtmlRenderCapabilityCatalog.Get("layout-grid");
HtmlCapabilityProfileBinding support = grid.GetProfileBinding(profile.Id);

Console.WriteLine($"{profile.Id} {profile.Version}: {profile.Promotion}");
Console.WriteLine($"{grid.Stages}: {support.Coverage}/{support.Handling}");
Console.WriteLine(string.Join(", ", support.ProviderIds));
```

`Qualified` describes the listed subset and stages; it does not mean an entire HTML or CSS specification. `Fallback`, `Ignored`, and `Rejected` are handling outcomes and carry stable diagnostics when content is changed or refused. `HtmlRenderCapabilityCatalog.Validate()` checks manifest references, ordering, promotion consistency, diagnostic coverage, and release evidence for stable-default bindings.

## Resource sessions


```csharp
var renderOptions = new HtmlRenderOptions {
    ResourceResolver = async (request, cancellationToken) =>
        await ResolveApprovedResourceAsync(request, cancellationToken)
};

HtmlResourceSession session = await HtmlResourceSession.ResolveAsync(
    source.ResourceManifest,
    renderOptions,
    cancellationToken: cancellationToken);

foreach (HtmlResourceSessionEntry resource in session.Resources) {
    Console.WriteLine($"{resource.CanonicalSource} {resource.ContentType} {resource.Sha256}");
}
```

The session owns one immutable policy and limit snapshot for the operation. It deduplicates canonical requests, validates MIME types, enforces request/count/per-resource/total-byte/import-depth budgets, and records accepted resource digests. Synchronous rendering uses the configured synchronous package resolver; application/network resolution remains an explicit asynchronous boundary.

The session checks its resource URL policy before invoking a resolver, even when a
manifest was planned under a more permissive policy. It also checks reported final
URIs before accepting content. URL transforms preserve the manifest's rewrite;
when the operation policy includes the planning transform, it resolves the original
input instead of transforming the planned URI again. Reusing the same transform
in intersected policies avoids duplicate URL rewrites. Resolvers must enforce that policy while following
redirects. `ResourceTimeout` cancels the resolver's token; cancellation is
cooperative, so a callback that ignores the token delays completion until it returns.
Content returned after the deadline is rejected. Use an isolated worker when a hard
termination boundary is required.

When an implicit section takes its title from a heading, `section.TitleHeading`
retains that heading's level, rich runs, style and source location. It remains
separate from `section.Blocks`, which contains the section body. If the heading
already belongs to the body, `TitleHeading` is null; read it from `Blocks`.

## Semantic envelope v2 and fidelity scoring


Current OfficeIMO semantic exports identify schema `2` and public-safe restoration metadata. Public-safe envelopes can be imported from untrusted input. A target-specific envelope marked `trusted-target` restores private target metadata only when the prepared input is trusted; otherwise the adapter uses the shared generic semantic path and reports the boundary. Schema `1` remains readable.

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word.Html;

HtmlRoundTripScore score = HtmlRoundTripScorer.Compare(sourceHtml, exportedHtml);
Console.WriteLine(score.Dimensions["structure"]);
Console.WriteLine(score.Dimensions["styles"]);

// After the caller saves, reopens, and exports a native artifact:
HtmlArtifactReloadEvidence reload = HtmlArtifactReloadEvidence.Succeeded("DOCX", reopenedDocument.ToHtml());
HtmlRoundTripScore verified = HtmlRoundTripScorer.Compare(sourceHtml, exportedHtml, reload);
Console.WriteLine(verified.Dimensions["artifact-reload"]);
```

Version 2 scores top-level fidelity dimensions independently. A dimension absent from both inputs is omitted rather than counted as a perfect result. Artifact reload evidence is intentionally caller-supplied: the score is marked verified only when a native artifact was successfully reopened and its re-exported HTML was compared with the original source.

Capability-gallery JSON and Markdown manifests retain the score schema version, top-level dimensions, artifact kind, and reload-verification flag as durable review evidence.

Conversion profile and trust are separate decisions. A `Document` or `HighFidelityPrint` profile does not make external resources trusted. Leave `Trust` as `Untrusted` for user-supplied HTML; set it to `Trusted` only when the caller controls the document and resource locations.

Normalized HTML output is policy-aware: hyperlink and resource URLs are evaluated separately, URL-bearing attributes are resolved against the configured base URI, disallowed URLs are removed, boolean attributes are normalized, event-handler attributes are stripped by default, and non-document executable elements are skipped. External bytes are loaded only through a caller-supplied bounded resolver. Normalized output is intended for clean review, gallery proof, and downstream adapter input selection, not as a browser sandbox.

## Image Sources


```csharp
string source = HtmlImageSourceResolver.ResolveImageSource(
    imageElement,
    baseUri,
    HtmlUrlPolicy.CreateOfficeIMOProfile());
```

## Image Data URIs


```csharp
if (HtmlImageDataUri.TryParse(source, out var dataUri) && dataUri.IsBase64) {
    byte[] bytes = dataUri.DecodeBytes();
    string extension = dataUri.FileExtension;
}
```

Use `HtmlDataUri` when the payload is textual. Its `DecodeText()` method honors a declared `charset` and uses UTF-8 only when the data URI does not declare one.

## Content provenance


`HtmlProvenance.Inspect(html)` reports embedded `<script type="application/c2pa">` carriers, external `<link rel="c2pa-manifest">` references, and provenance inside supported embedded image data URIs. `HtmlProvenance.Remove(html)` removes only selected, structurally valid carriers by default. Inspection and removal never fetch external resources. Optional cryptographic C2PA verification remains in `OfficeIMO.Security`.

## Concealed-content inspection and cleanup


`HtmlContentSafety.Inspect(html)` evaluates the bounded CSS cascade and reports hidden, transparent, tiny, zero-size, clipped, off-canvas, and low-contrast text together with comments, scripts/styles, templates, metadata, alternative text, ARIA labels, and hidden form values. `HtmlContentSafety.RemoveSelected(...)` removes only reviewed current findings—including exact Unicode ranges inside machine-only text nodes—and reinspects the serialized HTML. An empty file selection preserves the source bytes and encoding. No script runs and no external resource is fetched.

### Semantic tables and image links

`HtmlConversionDocument.SemanticDocument` retains structurally nested ARIA table,
row, rowgroup, cell and header roles alongside native HTML tables. Semantic rows
expose `SourceRowIndex`, including positions occupied by empty authored rows.
`CaptionRuns` contains authored caption text and inline formatting; inferred table
titles do not manufacture caption runs. Image resources retain the nearest
policy-normalized enclosing hyperlink for editable adapters.
