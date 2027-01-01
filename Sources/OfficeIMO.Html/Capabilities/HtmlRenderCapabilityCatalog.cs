namespace OfficeIMO.Html;

/// <summary>
/// Executable source of truth for versioned HTML document, rendering, and output compatibility contracts.
/// Entries classify exact subsets by processing stage and profile instead of implying complete specification support.
/// </summary>
public static partial class HtmlRenderCapabilityCatalog {
    /// <summary>Current machine-readable capability schema version.</summary>
    public const int SchemaVersion = 3;

    // Building the contracts is a one-time cost of several megabytes. Profile lookups during
    // conversion do not need them, so they live in their own type and build on first use.
    private static class CapabilityTable {
        internal static readonly IReadOnlyList<HtmlRenderCapability> Capabilities = new[] {
            Qualified("html-source-decoding", "HTML source", HtmlRenderCapabilityKind.Encoding,
                DocumentScope(HtmlCapabilityStages.SourceAndDecoding, HtmlCapabilitySpecificationIds.Encoding, HtmlCapabilitySpecificationIds.Html),
                Features("byte-order marks", "explicit caller encoding", "HTML meta charset", "web charset labels", "legacy code pages through the configured provider"),
                "Loads bounded source bytes through the configured encoding provider. Explicit caller encoding wins; otherwise the current path applies byte-order-mark and HTML meta-charset detection before producing the immutable source snapshot."),
            Qualified("html-document-parsing", "HTML document", HtmlRenderCapabilityKind.Html,
                DocumentScope(HtmlCapabilityStages.ParseAndPreserve, HtmlCapabilitySpecificationIds.Html),
                Features("full-document parsing", "contextual fragments for tables, SVG, MathML and ancestor forms", "HTML error recovery", "templates", "doctype and document mode", "source locations", "bounded native-to-owned projection"),
                "Parses bounded inert HTML through the selected provider and projects it into OfficeIMO-owned documents or independent contextual fragments without exposing provider objects. Raw-text/RCDATA fragment states, complete foreign-content qualification, and pre-allocation worker isolation remain outside this profile."),
            Qualified("html-owned-dom", "HTML document", HtmlRenderCapabilityKind.Dom,
                DocumentScope(HtmlCapabilityStages.DomAndQuery, HtmlCapabilitySpecificationIds.Dom, HtmlCapabilitySpecificationIds.Html),
                Features("owned nodes", "owned document fragments", "stable node IDs", "immutable snapshots", "mutable clones", "query selectors", "attributes", "text content", "detached editing history", "template contents"),
                "Exposes provider-neutral document and node contracts for query, inspection, cloning, bounded mutation, import, and immutable capture. Node IDs remain meaningful within an edit lineage and snapshot IDs distinguish independently frozen trees."),
            Qualified("html-serialization", "HTML document", HtmlRenderCapabilityKind.Html,
                DocumentScope(HtmlCapabilityStages.ParseAndPreserve, HtmlCapabilitySpecificationIds.Html),
                Features("owned-tree serialization", "canonical conversion HTML", "template contents", "bounded expanded output"),
                "Serializes the owned tree deterministically within configured limits. Edited output preserves document semantics and source locations where retained, without promising the original spelling of entities, whitespace inside tags, or invalid source syntax."),
            Qualified("css-cascade", "CSS cascade", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute, HtmlCapabilitySpecificationIds.CssCascade),
                Features("author stylesheets", "caller stylesheets", "inline styles", "!important", "inheritance", "custom properties", "@supports", "@layer", "revert-layer"),
                "Applies the bounded author cascade, selector specificity, cascade-layer ordering, layer rollback, inherited values, var() substitution, supported @supports conditions, and caller stylesheets appended after document styles. Supports-condition variable syntax is limited to 262,144 characters. For untrusted input, expanded variable values are limited to 262,144 characters, with 8,388,608 character-work units and 4,096 resolution charges per declaration; a declaration whose substitution exceeds a limit is discarded. Caller-trusted conversion profiles allow larger variable expansion."),
            QualifiedWithLimitations("css-selectors", "CSS selectors", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.DomAndQuery | HtmlCapabilityStages.CascadeAndCompute, HtmlCapabilitySpecificationIds.Selectors, HtmlCapabilitySpecificationIds.CssCascade),
                Features("type", "class", "id", "attribute", "namespace selectors", "selector lists", "combinators", "child and of-type pseudo-classes", "An+B pseudo-classes", ":lang()", ":is()/:where()/:not()", "owned nested qualified rules", "mixed nested declarations", "::before", "::after", "::marker"),
                "Matches bounded selector lists, stylesheet namespace bindings, and qualified CSS nesting through the OfficeIMO-owned path, including the listed structural, language, and logical pseudo-classes. Direct declaration runs retain their authored cascade position around nested qualified rules. Selector-list count and generated-character limits reject excessive nesting expansion before materialization. The retained provider covers wider selectors, property grammar, conditional-group evaluation, and recovery; provider-assisted pseudo-classes retain the owned namespace and combinator envelope. Dynamic state remains a runtime concern. Generated before, after, and list-marker content uses the same cascade. :empty follows deployed browser behavior, where whitespace text makes an element non-empty and comments do not.",
                Features("Selectors Level 4 whitespace-ignoring :empty semantics", ":host in one :is() or :where() list with elements of the shadow tree", "sibling and positional selectors across nodes in different slots")),
            Qualified("css-length-units", "CSS values", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssValues),
                Features("px", "pt", "pc", "in", "cm", "mm", "q", "em", "rem", "%", "vw/vh/vmin/vmax", "sv*/lv*/dv* viewport units", "cqw/cqh/cqi/cqb/cqmin/cqmax"),
                "Parses the listed units into an OfficeIMO-owned typed expression and resolves absolute, font-relative, percentage, static viewport-family, and bounded container-query lengths against explicit layout references. Writing-mode inference and font-metric-relative unit families remain outside this subset."),
            Qualified("css-length-math", "CSS values", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssValues),
                Features("calc()", "min()", "max()", "clamp()", "round()", "mod()", "rem()", "abs()", "sign()", "sin()/cos()/tan()", "asin()/acos()/atan()/atan2()", "pow()", "sqrt()", "hypot()", "log()", "exp()"),
                "Retains a bounded provider-independent expression tree through specified and computed-style inspection, then resolves percentages and relative units at used-value time with dimensional checks and explicit missing-context outcomes."),
            Qualified("css-color", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssColor),
                Features("named colors", "hex colors", "rgb()/rgba()", "hsl()/hsla()", "hwb()", "lab()/lch()", "oklab()/oklch()", "color() predefined spaces", "color-mix() in rectangular and polar spaces", "light-dark() with the light scheme", "transparent"),
                "Resolves the listed CSS Color 4 forms through the shared Drawing parser, including wide-gamut predefined spaces and premultiplied-alpha color mixing."),
            Fallback("css-color-fallback", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssColor),
                Features("relative color syntax", "unlisted color() spaces", "unlisted color-mix() interpolation spaces"),
                "Uses the property initial value and emits a typed diagnostic when a color expression is outside the declared static contract.",
                HtmlRenderDiagnosticCodes.ColorValueUnsupported,
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                HtmlRenderDiagnosticCodes.BorderPaintValueUnsupported),
            Qualified("css-backgrounds", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssImages),
                Features("background", "background-color", "background-image", "background-position", "background-repeat", "background-size", "background-origin", "background-clip", "background-attachment:scroll/local", "linear-gradient()", "repeating-linear-gradient()", "radial-gradient()", "repeating-radial-gradient()", "conic-gradient()", "repeating-conic-gradient()"),
                "Cascades background shorthands and longhands with declaration priority, source order and component resets. Paints bounded image layers against independent border, padding, or content positioning and clipping boxes, clips the background color with the final layer contract, and sizes and positions URL and gradient tiles with shared edge offsets, space/round distribution and operation-wide tile accounting. Gradients have no intrinsic aspect ratio; zero-sized tiles paint nothing. Retains vector linear and radial gradients plus bounded vector conic-gradient expansions across raster, SVG, and PDF outputs."),
            Fallback("css-backgrounds-fallback", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssImages),
                Features("unsupported background layers", "unsupported repeat modes", "background-attachment:fixed"),
                "Uses a diagnosed initial layer or repeat value when authored syntax is outside the declared static contract.",
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                HtmlRenderDiagnosticCodes.BackgroundImageRepeatUnsupported),
            Qualified("css-borders-effects", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssEffects),
                Features("border", "solid/dashed/dotted/double/groove/ridge/inset/outset", "collapsed table border conflict resolution", "system colors", "border-radius", "outline", "outline-color:invert", "box-shadow", "text-shadow", "opacity", "transform", "clip:rect() on absolute/fixed boxes", "clip-path basic shapes", "clip-path geometry boxes"),
                "Paints the declared border styles in whole CSS pixels, including two-tone three-dimensional edges, sides cut at their corners, dashes fitted to each side and collapsed-table conflict winners, where the strongest line covers a crossing, radius, deterministic backdrop-inverted outlines, box and text shadows with vector blur approximations, opacity, two-dimensional affine transforms on transformable boxes, and basic-shape clip-path forms against margin, border, padding, or content reference boxes. Ordinary non-replaced inline text, display:contents, table columns and column groups ignore transform and individual scale for layout and paint while retaining computed declarations. Replaced, atomic and blockified inline boxes retain applicable transforms. Legacy clip rectangles use four finite lengths or auto edges from the border-box origin on absolute or fixed boxes; empty rectangles hide paint and links while retaining source identity and named destinations. A text-shadow declaration over 65,536 UTF-16 characters or with more than 64 layers is unsupported; all shadows in that declaration are omitted. Supported declarations render up to the configured layer count. Clip-path declarations are limited to 262,144 characters and polygons to 4,096 vertices; values beyond those limits fall back without clipping."),
            Qualified("css-paint-effects", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssEffects),
                Features("mask-image gradients and images", "mask-mode", "mask-composite", "mix-blend-mode", "background-blend-mode", "isolation", "filter color functions", "filter:blur()", "filter:drop-shadow()", "corner-shape", "perspective", "three-dimensional transforms", "transform-style:preserve-3d", "backface-visibility", "-webkit-text-stroke", "paint-order", "text-emphasis", "initial-letter"),
                "Masks and blend modes stay native soft masks and blend modes in PDF. Color filters are applied to vector paint, text colors and images; color glyphs such as emoji keep the colors of their font and are reported, except for sequences that become one color glyph only through shaping, which are not reported. Blurs, soft drop shadows and planes seen in perspective become bitmaps of at most 4 megapixels each and 64 megapixels per document, and their text stays searchable, except for text inside an SVG; effects beyond those limits are reported and not drawn. Transforms that stay flat on the page remain vector. Boxes that share a preserve-3d space are painted in depth order without splitting planes that intersect. Table rows and cells apply masks, blending and color filters cell by cell. Emphasis marks are painted over, under or beside horizontal and vertical text. Initial letters that are both raised and sunken are approximated and reported."),
            Fallback("css-paint-effects-fallback", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssEffects),
                Features("filter:url()", "backdrop-filter", "mask-border", "mask-clip:text", "mask-clip:no-clip", "blend modes inside an SVG luminance mask", "blur() and drop-shadow() across the cells of a table row", "offset-path", "shape-outside", "other CSS properties without an implementation"),
                "Reports each authored property that is not implemented and could change the page once per document, at the first element that uses it. Interaction, scrolling, animation, speech and vendor-prefixed properties have no effect on a static page and are not reported.",
                HtmlRenderDiagnosticCodes.CssPropertyUnsupported),
            Fallback("css-borders-effects-fallback", "Color and paint", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBackgrounds, HtmlCapabilitySpecificationIds.CssEffects),
                Features("unsupported border paint", "unsupported radius", "unsupported shadow", "unsupported outline", "unsupported transform", "unsupported clip", "unsupported clip-path"),
                "Uses a typed omission or initial-value diagnostic when an effect is outside the declared static contract.",
                HtmlRenderDiagnosticCodes.BorderPaintValueUnsupported,
                HtmlRenderDiagnosticCodes.BorderRadiusValueUnsupported,
                HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported,
                HtmlRenderDiagnosticCodes.TextShadowValueUnsupported,
                HtmlRenderDiagnosticCodes.TextShadowLayerLimit,
                HtmlRenderDiagnosticCodes.OutlinePaintValueUnsupported,
                HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                HtmlRenderDiagnosticCodes.ClipPathValueUnsupported,
                HtmlRenderDiagnosticCodes.ClipValueUnsupported),
            Qualified("layout-block-inline", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssBoxLayout, HtmlCapabilitySpecificationIds.CssText),
                Features("block flow", "inline flow", "inline-block", "min-content, max-content and fit-content widths, heights and limits", "stretch and -webkit-fill-available sizes", "fit-content(<length-percentage>)", "box sizing", "aspect-ratio", "margins", "padding", "horizontal inline box advances", "ordinary inline containing-height basis", "ordinary empty inline-block baselines", "ordinary same-face inline paint", "line boxes", "fieldset borders with their legend", "box-decoration-break:slice/clone"),
                "Builds searchable block and inline layout with box-model and preferred-aspect-ratio sizing. Widths, heights and minimum/maximum constraints support min-content, max-content, fit-content and fit-content() lengths and percentages on blocks, inline-blocks, floats, positioned boxes, tables, flex and grid containers and their items, images, form controls and, for widths, generated boxes, including nested contributions, logical aliases and auto margins. stretch and -webkit-fill-available fill the containing block with the margins of the box, and a height without a definite containing height stays automatic. A box narrower than its right-to-left block is placed at the right edge, and one that is too wide extends to the left. Percentages that refer to the width being measured act as if the property was not set. A content-based height is not stretched, and content-based height limits use the height that the content takes without them. Keyword measurements use content-box edges; functional arguments honor box-sizing. Ordinary horizontal LTR inline margins, padding and borders participate in intrinsic contributions, token fitting and line placement, including signed margins, empty boxes and first/last fragments. Horizontal same-face empty inline-blocks retain surrounding font struts and bottom-edge baselines before wrapping, float fitting and following-line placement; empty wrappers and nowrap scopes preserve their participating struts. Ordinary inline and display:contents wrappers preserve the enclosing content-height basis during percentage-image measurement and layout; actual blockified flex/grid items retain their own basis. Ordinary same-face horizontal LTR inline text and empty boxes paint backgrounds and borders from the selected font box and text or strut baseline, including short lines and tall empty inline-block descendants. Visible ancestor decoration remains with hidden text or atomic descendants and zero-width leaders; each owner retains its own visibility. Generated leaders, mixed faces, bidi, vertical, displaced and replaced paint routes retain separate qualification limits. Supports fragment-aware inline background, border, radius, shadow, and outline painting. Slice retains only document-outer inline edges across line and page continuation fragments; clone repeats the complete decoration and its advances on each fragment."),
            Fallback("layout-intrinsic-box-sizing-fallback", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssBoxLayout),
                Features("intrinsic sizes of root, MathML, ruby and column-width boxes", "intrinsic heights of generated boxes", "intrinsic heights in vertical writing modes", "more than 32 nested intrinsic height limits"),
                "Reports intrinsic sizes that use auto sizing or omit their minimum/maximum constraint: those of the root element, MathML, ruby and boxes with a column-width, heights of generated boxes, sizes of boxes inside vertical text, heights in vertical writing modes, and height limits nested more than 32 levels deep. Non-replaced ordinary inline and display:contents declarations do not size a box and do not report this loss. Intrinsic grid-track sizing remains a separate supported contract.",
                HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported),
            Qualified("bidi-text", "Typography", HtmlRenderCapabilityKind.Css,
                TypographyScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssWritingModes, HtmlCapabilitySpecificationIds.Unicode17),
                Features("dir=ltr", "dir=rtl", "LRE", "RLE", "LRO", "RLO", "PDF", "LRI", "RLI", "FSI", "PDI"),
                "Uses the shared Drawing resolver for bounded Unicode embeddings, overrides, isolates, logical text retention, and deterministic visual positioning. The default managed provider and configured providers can retain eligible horizontal Arabic joining contexts across inline paint boundaries and paragraph-resolved neutral RTL slices with the selected font instance and complete source clusters. The managed static TrueType/CFF profile interprets font-selected Arabic joining and required ligatures, Arabic/Hebrew/Latin mark attachment and supported contextual substitutions; source Unicode remains owned once across normalized and ligature glyphs. Eligible zero-spacing horizontal LTR mark runs and resolved LTR/RTL slices in mixed paragraphs retain accepted glyph positions through painting; this does not qualify arbitrary spacing or non-horizontal paint."),
            Qualified("text-flow", "Typography", HtmlRenderCapabilityKind.Css,
                TypographyScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssText, HtmlCapabilitySpecificationIds.Unicode17),
                Features("white-space", "nowrap", "white-space:pre-line", "white-space-collapse", "text-wrap", "text-wrap-mode", "text-wrap-style:balance", "text-align", "text-align:justify", "text-align-last", "text-justify", "text-align:-webkit-center", "vertical-align", "text-transform:full-width", "text-transform:full-size-kana", "font-variant-caps:petite-caps", "Unicode/CJK line breaks", "overflow-wrap", "word-wrap", "word-break", "hyphens", "hyphenate-character", "hyphenate-limit-chars", "hyphenate-limit-lines", "hyphenate-limit-last:always", "hyphenate-limit-zone", "letter-spacing", "word-spacing", "text-decoration-line", "text-decoration-style", "text-decoration-color", "text-decoration-thickness", "text-decoration-skip-ink", "text-underline-offset", "text-overflow:ellipsis", "line-clamp", "-webkit-line-clamp", "tab-size"),
                "Builds managed line boxes with preserved or collapsed whitespace, punctuation-safe Unicode/CJK and ordinary hyphen/slash opportunities from the shared typography owner, manual soft-hyphen control, versioned US English and reformed German automatic hyphenation selected by each run's language, caller callback overrides, CSS character/line/last-line/zone limits, custom inserted characters without changing logical text, keep-all suppression of CJK-only boundaries, emergency wrapping, glyph and word spacing, inter-word, CJK and inter-character justification with start-aligned last and forced-break lines unless text-align-last says otherwise (right-to-left lines with inline boxes stay at start and report HtmlRenderCssPropertyUnsupported; text spread between its characters is painted per character without retained provider glyphs and reports HtmlRenderComplexTextShapingUnsupported when that changes its glyphs), CSS 2.1 vertical alignment of inline text, inline-blocks and images including line-relative top and bottom, balanced wrapping of blocks up to six lines, legacy -webkit- alignment of child blocks, independently colored decoration patterns, inherited numeric tab stops, end ellipsis, and bounded multi-line clamping. Ordinary horizontal text uses shared vector geometry for explicit decoration thickness and underline offsets, including font-relative and percentage lengths, and overline paint. Automatic underlines have the thickness and position browsers print and leave gaps around glyph ink in horizontal text, including right-to-left text and superscripts. Bands propagate through in-flow inline descendants and line wrapping, including anonymous flex text. Display-contents elements forward ancestor bands without originating their own. From-font metrics, vertical and form-control text, special underline positioning, decoration shadows, mixed-size overlines and line-throughs, independently decorated descendants, continuity across descendant inline margins/borders/padding, and non-solid pattern phase, spacing and ink retain named qualification limits. Empty and unsupported language tags have no invented pattern breaks."),
            Fallback("text-decoration-geometry-fallback", "Typography", HtmlRenderCapabilityKind.Css,
                TypographyScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssText),
                Features("text-decoration-thickness:from-font", "special underline positioning", "decoration shadows", "vertical and form-control decoration", "mixed-size overline and line-through or independently decorated descendants", "descendant inline margin/border/padding continuity", "non-solid decoration pattern phase/spacing/ink"),
                "Reports unqualified selected-face thickness metrics, specialized placement, decoration shadows and descendant or pattern geometry. Ancestor bands across descendant inline margins, borders and padding retain a specific continuity diagnostic. Ordinary horizontal explicit lengths retain their resolved thickness and offset; vertical text and form controls keep existing automatic underline/strike paint and reports an overline omission.",
                HtmlRenderDiagnosticCodes.TextDecorationThicknessApproximated,
                HtmlRenderDiagnosticCodes.TextDecorationLineUnsupported),
            Qualified("vertical-text", "Typography", HtmlRenderCapabilityKind.Css,
                TypographyScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssWritingModes, HtmlCapabilitySpecificationIds.Unicode17),
                Features("writing-mode:vertical-rl", "writing-mode:vertical-lr", "writing-mode:sideways-rl", "writing-mode:sideways-lr", "vertical block flow", "text-orientation:mixed", "text-orientation:upright", "text-orientation:sideways", "logical margin/padding/border/inset/size properties", "ruby", "ruby-position", "ruby-align", "::first-letter", "::first-line"),
                "Maps logical box geometry through the active writing mode, advances ordinary vertical block children in right-to-left or left-to-right columns, lays out searchable vertical inline text with upright CJK and emoji plus sideways Latin glyphs, preserves logical extraction through positioned glyph groups, places scaled ruby annotations over or under horizontal and vertical bases, and applies punctuation-aware first-letter plus actual-wrap-aware first-line styling."),
            Fallback("text-shaping-fallback", "Typography", HtmlRenderCapabilityKind.Css,
                TypographyScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssFonts, HtmlCapabilitySpecificationIds.Unicode17),
                Features("OpenType shaping outside the managed script and lookup subset", "small-caps glyph synthesis"),
                "Retains logical searchable text and reports approximation when the effective shaping provider declines a required operation or an eligible context cannot retain its selected font, direction and complete source clusters. The managed static multilingual profile supports font-directed mark attachment, cursive attachment and required Arabic ligatures, shapes Indic scripts, Sinhala, Thai, Lao, Khmer and Burmese, but declines variation anchors, feature variations, other scripts that need syllable shaping, and true vertical shaping. Interpreted font-selected mark positioning that legitimately has no applicable parent anchor is not a provider fallback. Complex spacing or non-horizontal paint that cannot retain complete provider glyphs remains an approximation. Managed small caps use diagnosed uppercase glyphs while browser output retains native CSS rendering.",
                HtmlRenderDiagnosticCodes.ComplexTextShapingUnsupported,
                HtmlRenderDiagnosticCodes.OpenTypeFeatureUnsupported,
                HtmlRenderDiagnosticCodes.FontVariantApproximated),
            Qualified("layout-flex", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssFlexbox),
                Features("display:flex", "display:inline-flex", "flex-direction", "flex-wrap", "flex", "gap", "alignment"),
                "Lays out bounded row and column flex containers, wrapping, gaps, ordering, intrinsic bases, and alignment."),
            Fallback("layout-flex-fallback", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssFlexbox),
                Features("unsupported flex property values", "unhandled flex formatting contexts"),
                "Uses diagnosed normal-flow or initial-value fallbacks for flex syntax outside the bounded contract.",
                HtmlRenderDiagnosticCodes.FlexLayoutPending,
                HtmlRenderDiagnosticCodes.FlexValueUnsupported),
            Qualified("layout-grid", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssGrid),
                Features("display:grid", "display:inline-grid", "grid-template-*", "grid-auto-*", "repeat()", "minmax()", "min-content", "max-content", "fit-content()", "column and row subgrid", "first-baseline alignment", "auto item minima", "gap", "numeric and named placement"),
                "Lays out bounded explicit and implicit grids, from right to left where the direction says so, with intrinsic and automatic item contributions, responsive repeats, fixed and intrinsic minimum tracks, inherited parent column tracks, first-baseline alignment, numeric placement, named areas, and named lines."),
            Fallback("layout-grid-fallback", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssGrid),
                Features("subgrid without a resolved parent grid", "unsupported track functions", "unsupported auto-flow values"),
                "Uses diagnosed auto tracks or normal flow for grid syntax outside the bounded contract.",
                HtmlRenderDiagnosticCodes.GridLayoutPending,
                HtmlRenderDiagnosticCodes.GridValueUnsupported),
            QualifiedWithLimitations("layout-columns", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssMulticol),
                Features("columns", "column-count", "column-width", "column-fill", "column-gap", "column-rule", "column-span", "break-before/after:column", "avoid-column"),
                "Builds bounded multi-column layout with sequential and balanced filling, rules, spanning blocks, and legal internal break points. Ordinary horizontal flow honors authored column boundaries and column-specific keeps, including empty siblings, nested block propagation, paragraph backtracking and oversized progress. Spanners include descendants through ordinary block, inline and display:contents ancestors in the same formatting context, retaining original source and cascade identity. Ordinary source ancestors consume height, min-height, max-height and aspect-ratio once across fragments and retain their percentage-height basis. Absolute descendants retain their containing block and paint once; a box longer than its containing block continues in the next columns, where it repeats table headers and footers and follows its own column and page breaks. A table's header and footer repeat in each column when each takes at most a quarter of its height. Ancestor opacity covers its source fragments; display:contents creates no opacity group. Sets before full-width spanners balance; the final set follows column-fill and shares the remaining declared or maximum height. Indefinite auto-fill uses the longest forced run; balanced filling permits unavoidable forced overflow. Min/max height and box sizing constrain the column box. Finite-height ordinary blocks continue visible overflow through the same column layout in paged, continuous and snapshot output without expanding normal-flow advance.",
                new[] { "Column breaks on table rows or on flex and grid items inside columns, and breaks in nested columns with a definite height, clipped overflow or a specialized parent, retain a diagnosed approximation with HtmlRenderMultiColumnValueUnsupported. A column break in a float of fixed height, or in a float inside another float, also moves the text beside it. A clip-path on an inline ancestor of an extracted column spanner is unsupported; the ancestor retains its original flow with that diagnostic and ThrowIfLoss rejection. Native-browser paint can differ where ancestor opacity covers an extracted spanner and in column-rule extents at fragmented spanners. Direct spanner column controls are inactive without an outer column context." }),
            QualifiedWithLimitations("paged-column-overflow", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssMulticol, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("physical-page column bands", "partial-page entry", "auto and fixed-height column sets", "visible overflow continuation", "authored text size", "atomic column content"),
                "Flows ordinary horizontal auto-fill regions, including terminal sets after full-width spanners, through the available columns in each physical page body. Partial entry, paragraph constraints, authored height and unused column height participate in layout. Spanners in eligible ordinary horizontal regions with auto or balanced filling honor their own and internal page breaks, fitting page keeps and natural paragraph fragmentation through the shared page planner. Distinct empty sibling boundaries retain their physical page transitions; shared before/after controls make one transition. Terminal auto-fill columns use the resulting physical page origin. Page controls are inactive in continuous and snapshot layout. Authored heights bound the final physical band; further columns overflow inline there. Maximum heights retain normal-flow advance while visible overflow paint continues independently. Ordinary non-spanning sets also support complete-set deferral and flex/grid allocations retaining their measured pre-projection block height and legal blank tails. Source text, links and destinations retain the shared PDF/image scene. Short fixed-height sets retain inline overflow columns, which the physical page can clip; authored clipping retains its existing contract. Notes use their separate page or originating-column reservation contract.",
                new[] { "Columns continue with the size of each page. A float, a positioned box or a table cell that crosses to a page of another width keeps the source layout of the content around it with HtmlRenderPagePseudoGeometryPending, as do reserved body space and height-dependent vertical alignment. Columns of a positioned box that lie outside the page are reported with HtmlRenderMultiColumnValueUnsupported. Pre-spanner sets retain their source balancing across page cuts. Balanced spanning-set overflow across physical pages reports HtmlRenderMultiColumnValueUnsupported because overflowing paint and following flow retain an approximation. A clip-path on an ancestor of a spanner retains the diagnosed source-flow boundary described by layout-columns. Page controls on ineligible spanner hosts, nested or transformed/vertical regions, atomic/floating hosts, and broader flex/grid intrinsic block sizing are outside the per-page qualification." }),
            QualifiedWithLimitations("paged-column-notes", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssMulticol, HtmlCapabilitySpecificationIds.CssPagedMedia, HtmlCapabilitySpecificationIds.CssGeneratedContent),
                Features("float:footnote with float-reference:column", "originating-column reservation", "long-note continuation", "atomic note content", "call-line reservation", "widow/orphan preservation", "PDF note navigation"),
                "Reserves notes in their call's column within non-spanning horizontal fixed-height column sets, continues long notes at legal cuts, preserves atomic content, and keeps fitting column sets together on physical pages. Body reservation accounts for the measured call line and deferral preserves widow/orphan rules. Continuous output keeps authored notes in normal flow.",
                new[] { "Spanning column groups and column sets taller than a page are outside this qualified column-note subset." }),
            QualifiedWithLimitations("paged-column-edge-floats", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssMulticol, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("float-reference:column", "float:top", "float:bottom", "float:block-start", "float:block-end", "whole column-edge boxes", "originating-column reservation", "column-note coexistence", "balanced column reservation", "bounded column deferral", "moved PDF destinations"),
                "Places whole horizontal-writing figures at their column edge, reserves space only in that column, and preserves body continuation, links and destinations. Shared reservations keep column notes and edge figures separate; balancing includes figure height without treating infeasible search probes as final resource failures.",
                new[] { "The qualified subset uses non-spanning horizontal column sets that fit a page and figures smaller than the column and page content areas. Continuous output and unsupported nested, full-column, oversized or nonhorizontal figures retain diagnosed normal flow. Notes within extracted figures use the separate page-note contract." }),
            Fallback("layout-columns-fallback", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssMulticol),
                Features("unsupported column values", "cross-page atomic column fragments"),
                "Uses diagnosed initial values or a bounded forced fragment when column content cannot be split safely.",
                HtmlRenderDiagnosticCodes.ForcedFragment,
                HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported),
            Qualified("layout-positioning", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPosition),
                Features("position:relative", "position:absolute", "position:fixed", "position:sticky", "position:running()", "insets", "z-index"),
                "Places relative, absolute, and fixed boxes in the declared containing-block model. A transformable box with a non-none transform establishes a local padding-box containing block for absolute and fixed descendants; only viewport-fixed boxes repeat on print pages. Captures named running elements for paged margin boxes, retains deterministic stacking, and captures sticky content at its stable static position. An absolute box taller than its page continues on the following pages with its own line, row and forced breaks and repeated table groups; fixed boxes keep their unbroken layout. Tables, row groups and rows are containing blocks. A box inside columns counts for their balanced height and continues in the next columns and pages, without repeated table groups or forced breaks; in columns with a fixed height it stays in its own column when it needs more columns than there are."),
            Fallback("layout-positioning-fallback", "Layout", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssPosition),
                Features("unsupported positioning modes", "unresolved insets", "unsupported static anchors"),
                "Uses a diagnosed static anchor, auto inset, or normal-flow placement when authored positioning is outside the declared contract.",
                HtmlRenderDiagnosticCodes.PositionInsetUnsupported,
                HtmlRenderDiagnosticCodes.PositioningModeUnsupported,
                HtmlRenderDiagnosticCodes.PositionStaticAnchorFallback,
                HtmlRenderDiagnosticCodes.PositionStickyStatic),
            QualifiedWithLimitations("layout-tables", "Layout", HtmlRenderCapabilityKind.Html,
                HtmlLayoutScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Html, HtmlCapabilitySpecificationIds.CssTables),
                Features("table", "caption", "thead", "tbody", "tfoot", "CSS table and inline-table boxes", "CSS table rows, cells and row groups", "anonymous table boxes", "rowspan", "colspan", "border-collapse", "empty-cells", "border, bordercolor, rules and frame attributes", "table-layout", "authored descendant intrinsic widths", "content-proportional auto columns", "percentage column priorities", "spanning percentage width requests", "unbreakable auto minima", "zero-width empty columns", "authored width box sizing and auto margins", "absolute table/row/cell height minima", "definite-table percentage row and single-row cell heights", "ordinary percentage-height cell descendants", "internal-table mixed math auto sizing", "top/middle/bottom cell alignment", "RTL physical columns", "authored zero padding", "independent parallel flex/grid table repetition", "safe rowspan row and content cuts"),
                "Builds bounded auto and fixed table grids with styled cell text, generated content, block line boundaries, atomic inline boxes, replaced images and fixed-width descendant contributions. CSS table, inline-table, row, cell and row-group boxes use this grid over the original DOM; anonymous boxes preserve selector relationships, inherited text styles, links and float clearance. Presentation-only boxes retain generic semantics unless the source declares native or ARIA table roles. Repeated col declarations apply their hints to each track; spanning contributions include inter-column spacing once. A cell width, or the largest one in a column, sets the preferred width of the column and its text wraps to it, down to its longest word; the largest minimum of a cell still applies. Space left over goes to columns without a width in proportion to their content, then to lengths, then to percentages, and percentages widen an automatic table outside cells and flex or grid items. Conflicting percentage hints fit in source-column order without expanding the table beyond its content minimums. Spanning percentage cells retain earlier column requests and distribute their remaining share by non-spanning preferred widths, using equal shares for empty tracks. Empty cells retain only their content and edges, including zero-width semantic cells. Pagination retains the original table's contributions on continuations. Safe row and within-row content cuts consume available blank source tails and retain spanning-cell text and structure identity while respecting cell, row, row-group and nested block keeps, text line carriers, atomic content and paragraph widows/orphans. Authored widths honor box sizing and horizontal auto margins. Supports absolute height minima, top/middle/bottom cell alignment, logical source order with RTL physical columns, spans, collapsed or separate borders, captions, CSS-classified row groups, and repeated paged headers and footers. Collapsed grids resolve winning edges before intrinsic and cell sizing, use half-width winning insets and outside perimeter halves, ignore table padding, and suppress row/column rules inside spans. Column width hints exclude column padding and border widths. Replaced images and controls with internal table display values retain their own inline boxes inside anonymous cells. Repeated groups reserve the outside halves and retain shared-rule paint over cell backgrounds. Following content can use the remaining space after a final footer. Items of flex and grid rows, including wrapped, reversed, aligned, spanning and nested rows, paginate table flows independently on pages of the same width. Each item reserves its own repeated groups and retains following content and table structure identity. Definite-table percentage row and single-row cell heights share the usable row grid while preserving content and absolute minima. Auto rows receive surplus height; fully specified shares scale to fill the grid. Absolute-only surplus is distributed evenly. Internal-table width and height math mixing percentages with nonzero lengths uses auto sizing; pure percentages and zero length terms retain percentage sizing.",
                new[] {
                    "In-flow generated text on table, row and row-group boxes retains its source order and styling through anonymous cells, including printed link destinations. Cell and caption generated content is supported. Generated fragments with unsupported display, floating or positioned formatting retain a typed loss. CSS-only column boxes, display:contents within a table boundary and orphan internal table boxes in inline flow use diagnosed approximations. Additional captions are omitted with a typed loss.",
                    "Ordinary horizontal block and inline-block percentage-height descendants in non-anonymous cells, including cells that span rows, use the final content height of a definite table/cell, preserving intrinsic minima, spacing and insets. This includes nested percentage chains, non-formatting wrappers, ordinary generated text boxes, effective min/max constraints, CSS variables, math and logical dimensions. Non-replaced inline and display:contents wrappers preserve the containing-height basis during initial layout, including image sizing against an absolute cell height; their authored heights do not make auto cells definite. Actual inline-blocks retain their independent basis. Consequential percentage content in anonymous or specialized contexts uses a source/property approximation rejected by ThrowIfLoss.",
                    "Table height goes to row groups first and then to the rows of each, with absolute and percentage heights of both. Extra height goes to the table body in proportion to its automatic groups and rows, and the height of a spanning cell to the automatic rows it covers. Percentage heights of spanning cells have no effect. Broader row compression and shared mixed-font baselines are not qualified.",
                    "Cyclic percentage sizing and percentage-width interactions with nested intrinsic tables are not qualified.",
                    "A cell taller than a page starts its content at the top, whatever its alignment, and an authored keep that no page can hold starts on a new page and continues on the next. Transformed or vertical cell content and nested table repetition across such cuts are not qualified. Fitting ordinary rows prefer existing boundaries; oversized rows and rows crossed by spans expose safe interior intervals. Content-free rows retain discrete boundaries. Width-changing span continuations retain source layout with a page-geometry approximation.",
                    "Independent parallel repetition is not qualified for vertical text, named pages inside items, page breaks inside a clipped box of fixed height, or page breaks in columns. Other contexts retain their existing fragmentation limits; source headers/footers may remain unrepeated. Repeated groups share the opacity, transforms and paint clipping around their table; a transform moves each page's part of a table with its repeated groups. Fragmented tables report suppression approximations rejected by ThrowIfLoss, as do detected shared repetition conflicts."
                }),
            Fallback("layout-tables-fallback", "Layout", HtmlRenderCapabilityKind.Html,
                HtmlLayoutScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.Html, HtmlCapabilitySpecificationIds.CssTables),
                Features("unsupported table property values", "malformed spanning grids", "unsupported CSS table structures", "specialized percentage-height cell descendants", "unsupported table-box generated formatting"),
                "Normalizes malformed spans, uses diagnosed approximations outside the bounded table structure and percentage height subset, and reports omitted captions or generated fragments.",
                HtmlRenderDiagnosticCodes.TableValueUnsupported),
            Qualified("generated-content", "Generated content", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssGeneratedContent),
                Features("content", "url() images", "mixed text and images", "attr()", "counter()", "counters()", "symbols()", "target-text()", "target-counter(page)", "target-counter(list-item)", "leader()", "quotes", "open-quote", "close-quote", "no-open-quote", "no-close-quote", "@counter-style", "counter-reset", "counter-set", "counter-increment", "::before", "::after", "::marker", "::footnote-call", "::footnote-marker", "counter(list-item)"),
                "Generates mixed secured images and quoted text, up to 64 authored nested quote pairs, attributes, standard and cross-reference counters, artifact-safe leaders, page targets through bounded paginator reflow, functional counter styles, and document-scoped named cyclic, fixed, numeric, alphabetic, symbolic, or additive counter styles with bounded range, pad, negative, prefix, suffix, and fallback handling. A quotes declaration over 8,192 UTF-16 characters uses the default quote pairs and emits a diagnostic."),
            Fallback("generated-content-fallback", "Generated content", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssGeneratedContent),
                Features("unsupported content expressions", "unsupported counter definitions"),
                "Omits an unsupported generated fragment and emits a typed diagnostic without changing source-flow text.",
                HtmlRenderDiagnosticCodes.GeneratedContentUnsupported,
                HtmlRenderDiagnosticCodes.GeneratedCounterUnsupported),
            Qualified("list-markers", "Generated content", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssGeneratedContent),
                Features("list-style-type", "list-style-position", "inside", "outside", "list-style-image", "::marker", "content", "counter(list-item)", "decimal", "decimal-leading-zero", "lower-alpha", "upper-alpha", "lower-roman", "upper-roman", "lower-greek", "cjk-decimal", "cjk-heavenly-stem", "cjk-earthly-branch", "cjk-ideographic", "japanese-informal", "japanese-formal", "korean-hangul-formal", "korean-hanja-informal", "korean-hanja-formal", "simp-chinese-informal", "simp-chinese-formal", "trad-chinese-informal", "trad-chinese-formal", "hiragana", "hiragana-iroha", "katakana", "katakana-iroha", "full-width", "symbols()", "@counter-style", "disc", "circle", "square", "quoted markers", "start", "reversed", "value"),
                "Formats standard, bounded longhand and alphabetic East Asian, functional, author-defined, image, styled generated, and unordered markers through the same counter-style and secured resource owners used by generated content and images, with inside or hanging outside geometry and canonical HTML list ordinals."),
            Qualified("paged-page-rules", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("@page", "size", "margin", "bleed", "marks:crop/cross", "per-page TrimBox/BleedBox", ":first", ":left", ":right", "named pages", "page-local viewport units", "nested block continuation reflow", "inline continuation reflow", "table row continuation reflow", "wrapped flex-line continuation reflow", "margin boxes", "side and corner margin-box geometry", "side margin-box automatic heights", "physical margin-box alignment", "margin-box intrinsic and fit-content() sizes", "margin-box borders and border-radius", "margin-box z-index", "vertical margin-box text", "margin-box letter-spacing, word-spacing, text-transform, white-space and direction", "margin-box layered backgrounds", "counter(page)", "counter(pages)", "string-set", "string()", "position:running()", "element()"),
                "Applies generic and named page masters, expands each print sheet around its trim page for resolved bleed and vector crop/registration marks, retains per-page TrimBox/BleedBox metadata for the PDF adapter, resolves geometry and viewport units per page, reconstructs logical source progress for text, nested blocks, safe table rows, and normal wrapped flex lines when masters change, resolves margin-box intrinsic heights from content laid out at the assigned width, or from the lines of vertical text, resolves all sixteen physical margin boxes with shared numeric dimensions and signed or automatic margins, allocates side heights from content at their final widths while keeping middle boxes centred, keeps competing boxes inside their own limits, applies corner intersections, stacking levels and positional or authored alignment, paints generated solid, image and gradient layers through the shared secured resource, background and border/padding/content clip owners, and emits page counters, running strings, and clipped vector running-element snapshots with first, start, last, and first-except selection."),
            Fallback("paged-page-rules-fallback", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("unsupported page selectors", "geometry changes across unsupported complex continuations", "unsupported margin content"),
                "Retains source-page layout for a continuation that cannot be reconstructed from logical source progress, or omits unsupported margin content, with a stable diagnostic while preserving document flow.",
                HtmlRenderDiagnosticCodes.PageMarginContentUnsupported,
                HtmlRenderDiagnosticCodes.PagePseudoGeometryPending,
                HtmlRenderDiagnosticCodes.PageSelectorPending,
                HtmlRenderDiagnosticCodes.PageSizeUnsupported,
                HtmlRenderDiagnosticCodes.PageBleedUnsupported,
                HtmlRenderDiagnosticCodes.PageMarksUnsupported,
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported),
            QualifiedWithLimitations("paged-page-floats", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("float-reference:page", "float:top", "float:bottom", "float:block-start", "float:block-end", "float:snap (nearest-edge compatibility)", "whole page-edge boxes", "body-space reservation", "bounded next-page deferral", "footnote coexistence", "source reading order", "clipped source anchors"),
                "Places whole horizontal-writing float boxes at the page content edge, reserves separate body space, preserves source anchors and reading order, and defers boxes across page masters without overlapping footnote reservations.",
                new[] { "The qualified subset uses horizontal-tb writing and boxes smaller than the page content area. Nested, full-page, oversized and nonhorizontal page floats retain diagnosed normal flow.", "Bare float:snap selects the nearest top or bottom edge from the source anchor as a bounded compatibility value; additional snap grammar is not qualified." }),
            Fallback("paged-page-floats-fallback", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("nested page-edge floats", "full-page and oversized page-edge floats", "nonhorizontal page-edge floats"),
                "Keeps unsupported page-edge float content in normal flow and emits a typed float diagnostic.",
                HtmlRenderDiagnosticCodes.FloatValueUnsupported),
            Qualified("paged-footnotes", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia, HtmlCapabilitySpecificationIds.CssGeneratedContent),
                Features("float:footnote", "inline footnotes", "block footnotes", "::footnote-call", "::footnote-marker", "mixed marker text and images", "page-area body layout", "counter(footnote)", "same-page reservation", "next-page deferral", "long-note continuation", "named pages", "table/flex/grid/column descendants", "PDF named destinations", "PDF Note structure"),
                "Extracts notes from supported layout containers, lays note bodies against the actual call-page footnote area, preserves mixed secured-image and text markers, reserves bounded page-bottom areas, converges boundary reflow through deterministic next-page deferral, continues long notes at legal line breaks, preserves named page geometry, emits bidirectional internal PDF navigation, and tags note content in reading order. Continuous output keeps authored note content in normal flow."),
            Qualified("paged-fragmentation", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("break-before", "break-after", "break-inside", "orphans", "widows", "box-decoration-break across page continuations", "table row and row-group break avoidance", "rowspan-safe table breaks", "aligned oversized-row line breaks", "table header repetition", "table footer repetition", "stable repeated table semantics"),
                "Honors bounded break constraints, text widows/orphans, inline decoration continuity, legal flex/grid/column break points, rowspan-safe and aligned line-level table breaks, and repeated table sections with stable logical structure identity."),
            Fallback("paged-fragmentation-fallback", "Paged media", HtmlRenderCapabilityKind.PagedMedia,
                PagedScope(HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssPagedMedia),
                Features("oversized atomic visuals", "unsplittable replaced content"),
                "Uses a diagnosed forced fragment when an atomic visual cannot fit or split within the active page master.",
                HtmlRenderDiagnosticCodes.ForcedFragment,
                HtmlRenderDiagnosticCodes.VisualFragmentUnsupported),
            Qualified("media-queries", "Media queries", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute, HtmlCapabilitySpecificationIds.CssConditional),
                Features("screen", "print", "width", "height", "orientation", "resolution", "color", "monochrome", "prefers-color-scheme", "prefers-reduced-motion", "hover", "pointer"),
                "Evaluates media type, surface geometry, orientation, and caller-selected deterministic static-environment features."),
            Qualified("container-queries", "Container queries", HtmlRenderCapabilityKind.Css,
                CssScope(HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout, HtmlCapabilitySpecificationIds.CssConditional),
                Features("container", "container-name", "container-type", "named queries", "size features", "range syntax", "style() queries", "container query units"),
                "Evaluates bounded named or nearest-ancestor inline-size and size queries, chained ranges, computed-equivalent style queries, and container-relative units during managed layout. Layout-dependent container sizing outside the bounded block sizing model remains conservative."),
            Qualified("web-fonts", "Fonts", HtmlRenderCapabilityKind.Resource,
                TypographyScope(HtmlCapabilityStages.SourceAndDecoding | HtmlCapabilityStages.CascadeAndCompute | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssFonts, HtmlCapabilitySpecificationIds.Unicode17),
                Features("@font-face", "font-family", "font-style italic/oblique angles", "font-stretch", "font-weight 1-1000", "nearest-face matching", "font-synthesis", "unicode-range", "TrueType glyf", "WOFF 1", "single-face WOFF 2", "CFF/CFF2", "standardized variable-font instances with avar 1.0", "fallback packs"),
                "Loads bounded policy-approved font programs, selects constrained faces by Unicode scalar range plus CSS-compatible numeric weight, stretch, and italic/oblique-angle matching, treats variation selectors and join controls as shaping inputs, and routes logical text through measurement, complete layout, rasterization, and accessible PDF outlines. OfficeIMO owns TrueType glyf, WOFF 1, CFF/CFF2, and standardized variable-font instances with avar 1.0 segment maps directly. Managed single-face WOFF 2 decoding is available on every target. Every outline program uses the bounded contract with cancellation, per-run character limits, and an operation-wide path-command budget."),
            Fallback("web-fonts-fallback", "Fonts", HtmlRenderCapabilityKind.Resource,
                TypographyScope(HtmlCapabilityStages.SourceAndDecoding | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.CssFonts, HtmlCapabilitySpecificationIds.Unicode17),
                Features("experimental avar 2.0 cross-axis mappings", "unsupported font containers or outline programs", "invalid font programs", "unavailable font sources"),
                "Rejects an unusable face with a typed diagnostic and continues through the declared font fallback chain.",
                HtmlRenderDiagnosticCodes.FontFaceUnavailable,
                HtmlRenderDiagnosticCodes.FontFormatUnsupported),
            Qualified("images", "Images", HtmlRenderCapabilityKind.Resource,
                ResourceScope(HtmlCapabilityStages.SourceAndDecoding | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Html, HtmlCapabilitySpecificationIds.CssImages),
                Features("img", "picture", "srcset", "PNG", "JPEG", "TIFF", "SVG", "WebP", "AVIF", "object-fit", "object-position", "image-orientation", "image-resolution"),
                "Resolves bounded responsive image candidates, normalizes embedded JPEG/TIFF orientation consistently across outputs, honors explicit CSS density, and paints supported raster and vector sources. AVIF uses the shared bounded AV1 decoder for 8, 10 and 12-bit YUV, RGB or monochrome pictures, single or as a grid, with crop, rotation and mirroring applied and optional same-size, same-depth full-range monochrome alpha. Full headers require one unlayered operating point, no timing/decoder model and one shown key frame. Primary grayscale supports full and limited range; typed picture sources retain active-media selection and source dimension hints. Film grain is added as the file describes it. Embedded ICC profiles of raster sources are applied to sRGB, and one that cannot be applied is reported. AVIF sequences and layered pictures are outside this decoder contract."),
            Qualified("svg", "SVG", HtmlRenderCapabilityKind.Resource,
                ResourceScope(HtmlCapabilityStages.ParseAndPreserve | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Svg2, HtmlCapabilitySpecificationIds.CssEffects),
                Features("inline svg", "paths", "basic shapes", "groups", "symbols", "use", "named/hex/rgb/hsl paint", "linearGradient", "radialGradient", "pattern fill and stroke", "context-fill/context-stroke", "marker-start", "marker-mid", "marker-end", "clipPath", "mask in user-space or object units", "mix-blend-mode", "feBlend", "feColorMatrix", "feComponentTransfer", "feComposite", "feConvolveMatrix", "feDiffuseLighting", "feDisplacementMap", "feDropShadow", "feFlood", "feGaussianBlur", "feImage", "feMerge", "feMorphology", "feOffset", "feSpecularLighting", "feTile", "feTurbulence", "CSS filter functions", "named filter inputs", "nested svg", "switch", "embedded SVG images", "foreignObject inline XHTML", "text", "gradient/pattern text paint", "text stroke", "logical ActualText", "tspan", "textPath", "textLength", "text-decoration", "letter-spacing", "word-spacing", "text-anchor", "dominant-baseline", "baseline-shift", "writing-mode", "text-orientation", "affine transforms"),
                "Treats inline SVG elements and SVG image resources as replaced content backed by the shared Drawing engine. Maps the listed bounded SVG subset, reusable symbols (also from another inline drawing of the document), gradients, object-bounding-box or user-space vector pattern fills and strokes, reusable start/middle/end marker scenes, local clips and masks, static filters, and caller-owned inline foreign-object viewports into the shared Drawing scene. OfficeIMO.Html supplies a depth- and node-bounded inline XHTML renderer with external resource resolution disabled. Positioned searchable text, referenced path placement, mixed-orientation vertical glyph layout, transforms, and standard blend modes remain vector. Simple unrouted blur/offset/drop-shadow filters retain a bounded vector approximation. Other shape and group filters run the listed primitives in bounded managed RGBA buffers, with named inputs, a color space per primitive, primitive subregions and rotated or skewed content. Filtered text becomes part of the bitmap and stays searchable, and its links stay active. Gradient-, pattern-, or stroke-painted glyphs remain vector outlines while one logical ActualText value is retained for SVG accessibility and PDF extraction."),
            Qualified("mathml", "MathML", HtmlRenderCapabilityKind.Html,
                HtmlLayoutScope(HtmlCapabilityStages.ParseAndPreserve | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.MathMlCore),
                Features("math", "mrow", "mtext", "mi", "mn", "mo", "mfrac", "msqrt", "mroot", "msup", "msub", "msubsup", "mmultiscripts", "mprescripts", "mfenced", "mtable", "mtr", "mtd", "menclose", "mphantom", "mpadded", "mover", "munder", "munderover", "semantics", "annotation", "display=block", "generic math font", "regular root weight/style", "authored font overrides", "library-selected PDF math fallback", "single-character math-auto", "static MATH constants", "designed math glyph constructions", "per-glyph math placement", "operator stretch opt-out", "ordinary-row operator form", "independent operator side spacing"),
                "MathML roots select the generic math family with regular weight/style and inherited font size; authored font overrides remain effective. Supplied mathematical faces and bounded installed TrueType/CFF fallback share the measurement and paint owner. Balanced PDF policy permits the fixed mathematical family set while keeping document-named host fonts blocked; portable policy disables installed discovery. Single-character identifiers use mathematical italic presentation while logical text remains unchanged. Static MATH constants drive fraction axis, shifts, gaps and rules, right/left script placement and scaling, limits and bars. Managed static font readers supply designed radical/fence/large-operator variants, bounded connector assemblies, per-glyph italic correction, two-height corner kerning and accent attachment. Explicit stretchy=false and largeop=false retain natural operators. Direct mo children in ordinary rows use a finite form/spacing dictionary. Authored prefix/infix/postfix form and independent nonnegative em/px/percent or unitless-zero side spacing share Core layout and retain HTML CSS-pixel units. Unsupported side syntax and detected authored presentation in unqualified embellished contexts produce approximation diagnostics. Complete operator dictionaries and embellished contexts remain outside this subset. Missing or unusable records retain deterministic fallback. Variable math metrics, complete matrix/stack construction and the full MathML attribute/CSS grammar remain outside this subset. Parses the listed Presentation MathML structures through the shared OfficeIMO.Core expression owner, lays them out as managed vectors with measured inline baselines, retains logical text in the shared scene and SVG text, and maps accessible descriptions into tagged PDF Formula containers while retaining logical actual text. Tagged PDF Formula elements carry recoverable UTF-8 MathML supplements. Exact original standalone MathML is retained when it represents the current DOM; edited, recovered or non-XML HTML MathML uses namespace-aware current serialization with a normalization diagnostic. Associated files require PDF 2.0, or PDF 1.7 under configured PDF/A-3 groundwork. Standalone PDF/UA-1 rejects these supplements; combined PDF/A-3b and PDF/UA-1 retains them. This mapping does not establish formal PDF conformance."),
            Fallback("mathml-fallback", "MathML", HtmlRenderCapabilityKind.Html,
                HtmlLayoutScope(HtmlCapabilityStages.ParseAndPreserve | HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.MathMlCore),
                Features("unsupported Presentation MathML elements", "Content MathML"),
                "Retains supported descendants or logical fallback text and emits a typed diagnostic for structures outside the declared MathML contract.",
                HtmlRenderDiagnosticCodes.MathMlContentUnsupported),
            Fallback("svg-fallback", "SVG", HtmlRenderCapabilityKind.Resource,
                ResourceScope(HtmlCapabilityStages.ParseAndPreserve | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Svg2),
                Features("external references", "external foreignObject resources", "unsupported paint servers"),
                "Retains supported geometry and uses a diagnosed raster or omission fallback for SVG features outside the bounded vector contract.",
                HtmlRenderDiagnosticCodes.SvgContentUnsupported,
                HtmlRenderDiagnosticCodes.SvgRasterFallback),
            Qualified("pdf-metadata", "Output metadata", HtmlRenderCapabilityKind.Output,
                OutputScope(HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Pdf20),
                Features("title", "author", "subject", "description", "keywords", "creator", "generator", "language", "reading direction"),
                "Carries normalized document metadata into the shared render result; PDF output maps title, author, subject, keywords, language, and reading direction."),
            Qualified("pdf-accessibility", "Output accessibility", HtmlRenderCapabilityKind.Output,
                OutputScope(HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Pdf20),
                Features("tagged PDF", "document language", "reading order", "headings", "lists", "tables", "notes", "links", "named destinations", "alternate text", "bounded structural validation"),
                "Maps semantic groups, including notes, into tagged PDF structures, emits internal links through named destinations, and exposes HtmlPdfAccessibilityValidator for deterministic language, parent-tree, hierarchy, marked-content, table, list, link, and figure checks."),
            Qualified("pdf-form-controls", "Interactive PDF forms", HtmlRenderCapabilityKind.Output,
                OutputScope(HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Pdf20, HtmlCapabilitySpecificationIds.Html),
                Features("text inputs", "password inputs", "file inputs", "text areas", "check boxes", "radio groups", "single-select", "multi-select", "required", "disabled and readonly", "maxlength", "accessible names", "static-output fallback"),
                "Retains standard HTML control semantics and geometry in the shared scene; PDF output emits positioned AcroForm widgets by default while image/SVG output, explicit static PDF mode, and diagnosed transformed, translucent, or clipped controls paint the same managed fallback visuals."),
            Rejected("resource-policy", "Resource safety", HtmlRenderCapabilityKind.Resource,
                ResourceScope(HtmlCapabilityStages.SourceAndDecoding | HtmlCapabilityStages.PaintAndOutput, HtmlCapabilitySpecificationIds.Html, HtmlCapabilitySpecificationIds.Url),
                Features("local files", "remote resources", "data URIs", "package resources", "hyperlinks"),
                "Rejects resources and links outside the caller-selected URL and host-resource policies before loading or emission.",
                "HtmlResourceRejectedByPolicy",
                "HyperlinkRejectedByPolicy",
                HtmlRenderDiagnosticCodes.HyperlinkTargetUnavailable,
                global::OfficeIMO.OfficeDiagnosticCodes.ImageResourceRejectedByPolicy,
                "FontResourceRejectedByPolicy",
                global::OfficeIMO.OfficeDiagnosticCodes.StylesheetResourceRejectedByPolicy),
            Fallback("unsupported-static-features", "Static output boundary", HtmlRenderCapabilityKind.Output,
                StaticBoundaryScope(HtmlCapabilityStages.Layout | HtmlCapabilityStages.PaintAndOutput | HtmlCapabilityStages.RuntimeAndInteraction, HtmlCapabilitySpecificationIds.Html, HtmlCapabilitySpecificationIds.CssEffects, HtmlCapabilitySpecificationIds.CssPosition),
                Features("scroll state", "sticky state", "animation", "3D transforms that reach behind the viewer"),
                "Captures a deterministic static representation when a dynamic feature has a meaningful snapshot; otherwise the feature is omitted or uses its initial value.",
                HtmlRenderDiagnosticCodes.OverflowScrollSnapshot,
                HtmlRenderDiagnosticCodes.PositionStickyStatic,
                HtmlRenderDiagnosticCodes.TransformValueUnsupported),
            Ignored("active-content", "Active content", HtmlRenderCapabilityKind.Html,
                StaticBoundaryScope(HtmlCapabilityStages.ParseAndPreserve | HtmlCapabilityStages.RuntimeAndInteraction, HtmlCapabilitySpecificationIds.Html),
                Features("script execution", "event handlers", "embedded active content"),
                "Does not execute active content during parsing, layout, or output generation.",
                "ScriptResourceRejectedByPolicy")
        };

        internal static readonly IReadOnlyDictionary<string, HtmlRenderCapability> ById =
            Capabilities.ToDictionary(capability => capability.Id, StringComparer.OrdinalIgnoreCase);

        internal static readonly IReadOnlyList<HtmlRenderCapability> All = Capabilities
            .OrderBy(capability => capability.Area, StringComparer.Ordinal)
            .ThenBy(capability => capability.Id, StringComparer.Ordinal)
            .ToList()
            .AsReadOnly();
    }

    private static IReadOnlyDictionary<string, HtmlRenderCapability> ById => CapabilityTable.ById;

    /// <summary>Gets all built-in renderer capability contracts in stable area and identifier order.</summary>
    public static IReadOnlyList<HtmlRenderCapability> All => CapabilityTable.All;

    /// <summary>Gets a renderer capability by stable identifier.</summary>
    public static HtmlRenderCapability Get(string id) {
        if (!TryGet(id, out HtmlRenderCapability capability)) {
            throw new ArgumentOutOfRangeException(nameof(id), id, "Unknown HTML renderer capability.");
        }
        return capability;
    }

    /// <summary>Attempts to get a renderer capability by stable identifier.</summary>
    public static bool TryGet(string? id, out HtmlRenderCapability capability) {
        if (!string.IsNullOrWhiteSpace(id)
            && ById.TryGetValue(id!.Trim(), out HtmlRenderCapability? found)
            && found != null) {
            capability = found;
            return true;
        }
        capability = null!;
        return false;
    }

    private static string[] Features(params string[] values) => values;

    private static HtmlRenderCapability Qualified(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        IEnumerable<string> features,
        string behavior,
        params string[] diagnostics) =>
        Create(id, area, kind, scope, HtmlCapabilityCoverage.Qualified, HtmlCapabilityHandling.Native, features, behavior, diagnostics);

    private static HtmlRenderCapability QualifiedWithLimitations(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        IEnumerable<string> features,
        string behavior,
        IEnumerable<string> limitations,
        params string[] diagnostics) {
        HtmlRenderCapability capability = Create(id, area, kind, scope, HtmlCapabilityCoverage.Qualified,
            HtmlCapabilityHandling.Native, features, behavior, diagnostics);
        return new HtmlRenderCapability(capability.Id, capability.Area, capability.Kind, capability.Stages,
            capability.ProfileBindings, capability.Features, capability.Behavior, limitations, capability.DiagnosticCodes);
    }

    private static HtmlRenderCapability Fallback(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        IEnumerable<string> features,
        string behavior,
        params string[] diagnostics) =>
        Create(id, area, kind, scope, HtmlCapabilityCoverage.Partial, HtmlCapabilityHandling.Fallback, features, behavior, diagnostics);

    private static HtmlRenderCapability Ignored(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        IEnumerable<string> features,
        string behavior,
        params string[] diagnostics) =>
        Create(id, area, kind, scope, HtmlCapabilityCoverage.Unsupported, HtmlCapabilityHandling.Ignored, features, behavior, diagnostics);

    private static HtmlRenderCapability Rejected(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        IEnumerable<string> features,
        string behavior,
        params string[] diagnostics) =>
        Create(id, area, kind, scope, HtmlCapabilityCoverage.Qualified, HtmlCapabilityHandling.Rejected, features, behavior, diagnostics);

    private static HtmlRenderCapability Create(
        string id,
        string area,
        HtmlRenderCapabilityKind kind,
        CapabilityScope scope,
        HtmlCapabilityCoverage coverage,
        HtmlCapabilityHandling handling,
        IEnumerable<string> features,
        string behavior,
        IEnumerable<string> diagnostics) {
        string[] featureArray = features.ToArray();
        IEnumerable<string> limitations = handling == HtmlCapabilityHandling.Native
            ? Array.Empty<string>()
            : featureArray;
        HtmlCapabilityProfileBinding[] bindings = scope.ProfileIds.Select(profileId =>
            new HtmlCapabilityProfileBinding(
                profileId,
                coverage,
                handling,
                HtmlCapabilityMaturity.Required,
                PromotionFor(profileId),
                scope.ProviderIds,
                scope.SpecificationIds,
                scope.GetEvidenceIds(profileId, id),
                scope.OptionalProviderIds)).ToArray();
        return new HtmlRenderCapability(id, area, kind, scope.Stages, bindings, featureArray, behavior, limitations, diagnostics);
    }

    private static CapabilityScope DocumentScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            new[] { HtmlCapabilityProfileIds.WebDocumentV1, HtmlCapabilityProfileIds.StaticScreenV1, HtmlCapabilityProfileIds.PagedPrintV1 },
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtmlCore, HtmlCapabilityProviderIds.AngleSharpHtml },
            specifications,
            DocumentEvidenceIds);

    private static CapabilityScope CssScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            StaticAndPagedProfiles(),
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.AngleSharpHtml, HtmlCapabilityProviderIds.AngleSharpCss },
            WithCssSnapshot(specifications),
            StaticEvidenceIds);

    private static CapabilityScope TypographyScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            StaticAndPagedProfiles(),
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.OfficeIMOCore, HtmlCapabilityProviderIds.AngleSharpCss },
            WithCssSnapshot(specifications),
            StaticEvidenceIds,
            new[] { HtmlCapabilityProviderIds.CallerTextShaper });

    private static CapabilityScope HtmlLayoutScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            StaticAndPagedProfiles(),
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.OfficeIMOCore, HtmlCapabilityProviderIds.AngleSharpHtml, HtmlCapabilityProviderIds.AngleSharpCss },
            specifications,
            StaticEvidenceIds);

    private static CapabilityScope PagedScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            new[] { HtmlCapabilityProfileIds.PagedPrintV1 },
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.OfficeIMOHtmlPdf, HtmlCapabilityProviderIds.OfficeIMOPdf, HtmlCapabilityProviderIds.AngleSharpHtml, HtmlCapabilityProviderIds.AngleSharpCss },
            WithCssSnapshot(specifications),
            StaticEvidenceIds);

    private static CapabilityScope ResourceScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            StaticAndPagedProfiles(),
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.OfficeIMOCore, HtmlCapabilityProviderIds.AngleSharpHtml },
            specifications,
            StaticEvidenceIds);

    private static CapabilityScope OutputScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            new[] { HtmlCapabilityProfileIds.PagedPrintV1 },
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtmlPdf, HtmlCapabilityProviderIds.OfficeIMOPdf },
            specifications,
            StaticEvidenceIds);

    private static CapabilityScope StaticBoundaryScope(HtmlCapabilityStages stages, params string[] specifications) =>
        ScopeByProfile(stages,
            StaticAndPagedProfiles(),
            new[] { HtmlCapabilityProviderIds.OfficeIMOHtml, HtmlCapabilityProviderIds.AngleSharpHtml, HtmlCapabilityProviderIds.AngleSharpCss },
            specifications,
            StaticEvidenceIds);

    private static CapabilityScope Scope(
        HtmlCapabilityStages stages,
        IEnumerable<string> profiles,
        IEnumerable<string> providers,
        IEnumerable<string> specifications,
        IEnumerable<string> evidence,
        IEnumerable<string>? optionalProviders = null) =>
        new CapabilityScope(stages, profiles, providers, specifications, (_, _) => evidence, optionalProviders);

    private static CapabilityScope ScopeByProfile(
        HtmlCapabilityStages stages,
        IEnumerable<string> profiles,
        IEnumerable<string> providers,
        IEnumerable<string> specifications,
        Func<string, string, IEnumerable<string>> evidence,
        IEnumerable<string>? optionalProviders = null) =>
        new CapabilityScope(stages, profiles, providers, specifications, evidence, optionalProviders);

    private static string[] StaticAndPagedProfiles() =>
        new[] { HtmlCapabilityProfileIds.StaticScreenV1, HtmlCapabilityProfileIds.PagedPrintV1 };

    private static string[] DocumentEvidenceIds(string profileId, string capabilityId) {
        if (string.Equals(profileId, HtmlCapabilityProfileIds.WebDocumentV1, StringComparison.OrdinalIgnoreCase)) {
            return new[] { HtmlCapabilityEvidenceIds.OfficeIMOHtmlTests, HtmlCapabilityEvidenceIds.DocumentFoundation };
        }
        HashSet<string> selectedCapabilities;
        string selectedEvidence;
        if (string.Equals(profileId, HtmlCapabilityProfileIds.PagedPrintV1, StringComparison.OrdinalIgnoreCase)) {
            selectedCapabilities = H4AdvancedHeldOutCapabilities.Paged;
            selectedEvidence = HtmlCapabilityEvidenceIds.H4PagedAdvancedHeldOut;
        } else {
            selectedCapabilities = H4AdvancedHeldOutCapabilities.Screen;
            selectedEvidence = HtmlCapabilityEvidenceIds.H4ScreenAdvancedHeldOut;
        }
        return selectedCapabilities.Contains(capabilityId)
            ? new[] { HtmlCapabilityEvidenceIds.OfficeIMOHtmlTests, HtmlCapabilityEvidenceIds.DocumentFoundation, selectedEvidence }
            : new[] { HtmlCapabilityEvidenceIds.OfficeIMOHtmlTests, HtmlCapabilityEvidenceIds.DocumentFoundation };
    }

    private static string[] StaticEvidenceIds(string profileId, string capabilityId) {
        HashSet<string> selectedCapabilities;
        string selectedEvidence;
        if (string.Equals(profileId, HtmlCapabilityProfileIds.PagedPrintV1, StringComparison.OrdinalIgnoreCase)) {
            selectedCapabilities = H4AdvancedHeldOutCapabilities.Paged;
            selectedEvidence = HtmlCapabilityEvidenceIds.H4PagedAdvancedHeldOut;
        } else {
            selectedCapabilities = H4AdvancedHeldOutCapabilities.Screen;
            selectedEvidence = HtmlCapabilityEvidenceIds.H4ScreenAdvancedHeldOut;
        }
        if (selectedCapabilities.Contains(capabilityId)) {
            return new[] {
                HtmlCapabilityEvidenceIds.OfficeIMOHtmlTests,
                string.Equals(profileId, HtmlCapabilityProfileIds.PagedPrintV1, StringComparison.OrdinalIgnoreCase)
                    ? HtmlCapabilityEvidenceIds.H4PagedRepresentative
                    : HtmlCapabilityEvidenceIds.H4ScreenRepresentative,
                selectedEvidence
            };
        }
        return new[] {
            HtmlCapabilityEvidenceIds.OfficeIMOHtmlTests,
            string.Equals(profileId, HtmlCapabilityProfileIds.PagedPrintV1, StringComparison.OrdinalIgnoreCase)
                ? HtmlCapabilityEvidenceIds.H4PagedRepresentative
                : HtmlCapabilityEvidenceIds.H4ScreenRepresentative
        };
    }

    // Every capability asks whether the held-out selections name it; build each selection set once.
    private static class H4AdvancedHeldOutCapabilities {
        internal static readonly HashSet<string> Paged = new(
            CreateH4AdvancedHeldOutPagedSelections().Select(selection => selection.CapabilityId), StringComparer.OrdinalIgnoreCase);
        internal static readonly HashSet<string> Screen = new(
            CreateH4AdvancedHeldOutScreenSelections().Select(selection => selection.CapabilityId), StringComparer.OrdinalIgnoreCase);
    }

    private static string[] WithCssSnapshot(IEnumerable<string> specifications) =>
        new[] { HtmlCapabilitySpecificationIds.CssSnapshot }.Concat(specifications).ToArray();

    private static HtmlCapabilityPromotionState PromotionFor(string profileId) =>
        string.Equals(profileId, HtmlCapabilityProfileIds.WebDocumentV1, StringComparison.OrdinalIgnoreCase)
            ? HtmlCapabilityPromotionState.QualifiedOptIn
            : HtmlCapabilityPromotionState.StableDefault;

    private sealed class CapabilityScope {
        internal CapabilityScope(
            HtmlCapabilityStages stages,
            IEnumerable<string> profileIds,
            IEnumerable<string> providerIds,
            IEnumerable<string> specificationIds,
            Func<string, string, IEnumerable<string>> evidenceIds,
            IEnumerable<string>? optionalProviderIds) {
            if (stages == HtmlCapabilityStages.None) throw new ArgumentOutOfRangeException(nameof(stages));
            Stages = stages;
            ProfileIds = HtmlCapabilityContractValue.Normalize(profileIds, nameof(profileIds));
            ProviderIds = HtmlCapabilityContractValue.Normalize(providerIds, nameof(providerIds));
            OptionalProviderIds = HtmlCapabilityContractValue.Normalize(optionalProviderIds ?? Array.Empty<string>(), nameof(optionalProviderIds));
            SpecificationIds = HtmlCapabilityContractValue.Normalize(specificationIds, nameof(specificationIds));
            _evidenceIds = evidenceIds ?? throw new ArgumentNullException(nameof(evidenceIds));
        }

        internal HtmlCapabilityStages Stages { get; }
        internal IReadOnlyList<string> ProfileIds { get; }
        internal IReadOnlyList<string> ProviderIds { get; }
        internal IReadOnlyList<string> OptionalProviderIds { get; }
        internal IReadOnlyList<string> SpecificationIds { get; }
        private readonly Func<string, string, IEnumerable<string>> _evidenceIds;

        internal IReadOnlyList<string> GetEvidenceIds(string profileId, string capabilityId) =>
            HtmlCapabilityContractValue.Normalize(_evidenceIds(profileId, capabilityId), nameof(_evidenceIds));
    }
}
