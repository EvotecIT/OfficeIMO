using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Page-level configuration (size, margins, default styles) and content/footers.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfPageBuilder {
    private readonly PdfDocument _doc;
    private readonly PdfCreateOptions _options;
    internal PdfCreateOptions Options => _options;
    internal PdfPageBuilder(PdfDocument doc, PdfCreateOptions options) { _doc = doc; _options = options; }

    /// <summary>Page size, margins, orientation and running headers and footers of this page group's options snapshot.</summary>
    public PdfPageSetup PageSetup => _options.PageSetup;

    /// <summary>Sets or clears the parity required at the start of a later page group. Optionally uses the continuing page number before this group's numbering restart.</summary>
    public PdfPageBuilder StartOnPageParity(PdfPageParity? parity, bool useContinuingPageNumber = false) {
        Options.PageStartParity = parity;
        Options.UseContinuingPageNumberForStartParity = useContinuingPageNumber;
        return this;
    }

    /// <summary>Continues this page group on the current page when its page size matches, as a continuous section does.</summary>
    internal PdfPageBuilder ContinueOnCurrentPage(bool continueOnCurrentPage = true) {
        Options.ContinuesCurrentPage = continueOnCurrentPage;
        return this;
    }

    /// <summary>Numbers the lines of this group's body text, or not.</summary>
    internal PdfPageBuilder NumberLines(PdfLineNumbering? numbering) {
        Options.LineNumbering = numbering;
        return this;
    }

    /// <summary>
    /// Aligns the body between the top and bottom margins of every page in this group. As in Word, a page with footnotes
    /// is justified but neither centred nor moved down, and sections sharing a page only do so when they all agree.
    /// </summary>
    internal PdfPageBuilder AlignContentVertically(OfficeSectionVerticalAlignment alignment) {
        Options.VerticalContentAlignment = alignment;
        return this;
    }

    /// <summary>Sets page size using a predefined <see cref="OfficePageSize"/>.</summary>
    public PdfPageBuilder Size(OfficePageSize size) {
        Guard.Positive(size.Width.ToPoints(), nameof(size));
        Guard.Positive(size.Height.ToPoints(), nameof(size));
        Options.PageSize = size;
        return this;
    }
    /// <summary>Sets custom page size in points.</summary>
    public PdfPageBuilder Size(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height) {
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        Options.PageWidth = width;
        Options.PageHeight = height;
        return this;
    }
    /// <summary>Sets page orientation while preserving the current page size dimensions.</summary>
    public PdfPageBuilder Orientation(OfficePageOrientation orientation) {
        var oriented = new OfficePageSize(Options.PageWidth, Options.PageHeight).WithOrientation(orientation);
        Options.PageWidth = oriented.Width;
        Options.PageHeight = oriented.Height;
        return this;
    }
    /// <summary>Sets or clears the page background color.</summary>
    public PdfPageBuilder Background(global::OfficeIMO.OfficeColor? color) {
        Options.BackgroundColor = color;
        return this;
    }
    /// <summary>Sets or clears the page-scoped text or image watermark drawn centered behind page content.</summary>
    public PdfPageBuilder Watermark(PdfWatermarkOptions? watermark) {
        Options.Watermark = watermark;
        return this;
    }
    /// <summary>Sets or clears the first-page watermark drawn behind page content.</summary>
    public PdfPageBuilder FirstPageWatermark(PdfWatermarkOptions? watermark) {
        Options.FirstPageWatermark = watermark;
        return this;
    }
    /// <summary>Suppresses the inherited watermark on the first page.</summary>
    public PdfPageBuilder SuppressFirstPageWatermark() {
        Options.SuppressFirstPageWatermark();
        return this;
    }
    /// <summary>Sets or clears the even-page watermark drawn behind page content.</summary>
    public PdfPageBuilder EvenPagesWatermark(PdfWatermarkOptions? watermark) {
        Options.EvenPageWatermark = watermark;
        return this;
    }
    /// <summary>Suppresses the inherited watermark on even pages.</summary>
    public PdfPageBuilder SuppressEvenPagesWatermark() {
        Options.SuppressEvenPageWatermark();
        return this;
    }
    /// <summary>Sets or clears the page-scoped page border.</summary>
    public PdfPageBuilder PageBorder(PdfPageBorder? border) {
        Options.PageBorder = border;
        return this;
    }
    /// <summary>Sets a page-scoped page border.</summary>
    public PdfPageBuilder PageBorder(global::OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? inset = null, double? opacity = null, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle = OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid) {
        var border = new PdfPageBorder {
            DashStyle = dashStyle
        };
        if (color.HasValue) border.Color = color.Value;
        if (width.HasValue) border.Width = width.Value;
        if (inset.HasValue) border.Inset = inset.Value;
        if (opacity.HasValue) border.Opacity = opacity.Value;
        Options.PageBorder = border;
        return this;
    }
    /// <summary>Sets or clears the page-scoped background image.</summary>
    public PdfPageBuilder BackgroundImage(PdfPageBackgroundImage? image) {
        Options.PageBackgroundImage = image;
        return this;
    }
    /// <summary>Sets a page-scoped background image.</summary>
    public PdfPageBuilder BackgroundImage(byte[] imageBytes, OfficeIMO.OfficeImageFit fit = OfficeIMO.OfficeImageFit.Cover, double? opacity = null) {
        var image = new PdfPageBackgroundImage(imageBytes) {
            Fit = fit
        };
        if (opacity.HasValue) image.Opacity = opacity.Value;
        Options.PageBackgroundImage = image;
        return this;
    }
    /// <summary>Adds a page-scoped background shape rendered behind page content.</summary>
    public PdfPageBuilder BackgroundShape(PdfPageBackgroundShape shape) {
        Options.AddPageBackgroundShape(shape);
        return this;
    }
    /// <summary>Replaces or clears page-scoped background shapes.</summary>
    public PdfPageBuilder BackgroundShapes(System.Collections.Generic.IEnumerable<PdfPageBackgroundShape>? shapes) {
        Options.PageBackgroundShapes = shapes?.ToList();
        return this;
    }
    /// <summary>Clears page-scoped background shapes.</summary>
    public PdfPageBuilder ClearBackgroundShapes() {
        Options.ClearPageBackgroundShapes();
        return this;
    }
    /// <summary>Adds a page-scoped rectangle background shape.</summary>
    public PdfPageBuilder BackgroundRectangle(global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.Rectangle(x, y, width, height, fill, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped rounded rectangle background shape.</summary>
    public PdfPageBuilder BackgroundRoundedRectangle(global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeLength cornerRadius, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.RoundedRectangle(x, y, width, height, cornerRadius, fill, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped ellipse background shape.</summary>
    public PdfPageBuilder BackgroundEllipse(global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.Ellipse(x, y, width, height, fill, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped top background band using the current page size.</summary>
    public PdfPageBuilder BackgroundTopBand(global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeLength insetX = default, global::OfficeIMO.OfficeLength offsetY = default, global::OfficeIMO.OfficeLength cornerRadius = default, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.TopBand(Options.PageWidth, Options.PageHeight, height, fill, insetX, offsetY, cornerRadius, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped bottom background band using the current page size.</summary>
    public PdfPageBuilder BackgroundBottomBand(global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeLength insetX = default, global::OfficeIMO.OfficeLength offsetY = default, global::OfficeIMO.OfficeLength cornerRadius = default, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.BottomBand(Options.PageWidth, Options.PageHeight, height, fill, insetX, offsetY, cornerRadius, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped left background band using the current page size.</summary>
    public PdfPageBuilder BackgroundLeftBand(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeLength insetY = default, global::OfficeIMO.OfficeLength offsetX = default, global::OfficeIMO.OfficeLength cornerRadius = default, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.LeftBand(Options.PageWidth, Options.PageHeight, width, fill, insetY, offsetX, cornerRadius, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Adds a page-scoped right background band using the current page size.</summary>
    public PdfPageBuilder BackgroundRightBand(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeLength insetY = default, global::OfficeIMO.OfficeLength offsetX = default, global::OfficeIMO.OfficeLength cornerRadius = default, global::OfficeIMO.OfficeColor? stroke = null, global::OfficeIMO.OfficeLength strokeWidth = default, double? fillOpacity = null, double? strokeOpacity = null, OfficeIMO.Drawing.OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.RightBand(Options.PageWidth, Options.PageHeight, width, fill, insetY, offsetX, cornerRadius, stroke, strokeWidth, fillOpacity, strokeOpacity, fillGradient));
    /// <summary>Sets page orientation to portrait while preserving the current page size dimensions.</summary>
    public PdfPageBuilder Portrait() => Orientation(OfficePageOrientation.Portrait);
    /// <summary>Sets page orientation to landscape while preserving the current page size dimensions.</summary>
    public PdfPageBuilder Landscape() => Orientation(OfficePageOrientation.Landscape);
    /// <summary>Sets uniform page margins (all sides in points).</summary>
    public PdfPageBuilder Margin(global::OfficeIMO.OfficeLength all) {
        Guard.NonNegative(all.ToPoints(), nameof(all));
        Options.MarginLeft = Options.MarginRight = Options.MarginTop = Options.MarginBottom = all;
        return this;
    }
    /// <summary>Sets page margins from a reusable margin value.</summary>
    public PdfPageBuilder Margin(OfficeInsets margins) {
        Options.Margins = margins;
        return this;
    }
    /// <summary>Swaps left and right margins on even visible page numbers, including numbering restarts.</summary>
    public PdfPageBuilder MirrorMargins(bool enabled = true) {
        Options.MirrorMargins = enabled;
        return this;
    }
    /// <summary>Sets page margins (left, top, right, bottom in points).</summary>
    public PdfPageBuilder Margin(global::OfficeIMO.OfficeLength left, global::OfficeIMO.OfficeLength top, global::OfficeIMO.OfficeLength right, global::OfficeIMO.OfficeLength bottom) {
        Guard.NonNegative(left.ToPoints(), nameof(left));
        Guard.NonNegative(top.ToPoints(), nameof(top));
        Guard.NonNegative(right.ToPoints(), nameof(right));
        Guard.NonNegative(bottom.ToPoints(), nameof(bottom));
        Options.MarginLeft = left;
        Options.MarginTop = top;
        Options.MarginRight = right;
        Options.MarginBottom = bottom;
        return this;
    }

    /// <summary>Sets or clears page-scoped TrimBox and BleedBox geometry.</summary>
    public PdfPageBuilder PrintProductionPageBoxes(PdfPrintProductionPageBoxes? boxes) {
        Options.PrintProductionPageBoxes = boxes;
        return this;
    }

    /// <summary>Sets the first visible page number for this page or section flow.</summary>
    public PdfPageBuilder PageNumberStart(int start) {
        Options.PageNumberStart = start;
        return this;
    }

    /// <summary>Sets the visible page-number style for this page or section flow.</summary>
    public PdfPageBuilder PageNumberStyle(PdfPageNumberStyle style) {
        Options.PageNumberStyle = style;
        return this;
    }

    /// <summary>Applies reusable page-scoped default styles.</summary>
    public PdfPageBuilder Theme(PdfTheme theme) { Guard.NotNull(theme, nameof(theme)); theme.Clone().ApplyTo(Options); return this; }
    /// <summary>Applies a shared, page-scoped font, fallback, language, and shaping profile.</summary>
    public PdfPageBuilder Typography(OfficeIMO.Drawing.OfficeRenderingProfile profile, OfficeIMO.Drawing.OfficeRenderingProfileApplyMode mode = OfficeIMO.Drawing.OfficeRenderingProfileApplyMode.Replace) { Options.UseRenderingProfile(profile, mode); return this; }
    /// <summary>Uses a caller-supplied TrueType font family for this composed page or section.</summary>
    [PowerForge.Fluent.FluentMutator("FontFamily")]
    internal PdfPageBuilder UseFontFamily(PdfEmbeddedFontFamily fontFamily) { Options.UseFontFamily(fontFamily); return this; }
    /// <summary>Registers a planned embedded-font fallback set for generated rich text runs on this composed page or section.</summary>
    public PdfPageBuilder RegisterEmbeddedFontFallbacks(PdfEmbeddedFontFallbackSet fallbackSet) { Options.RegisterEmbeddedFontFallbacks(fallbackSet); return this; }
    /// <summary>Applies OfficeIMO's built-in generated-text fallback groups for this composed page or section.</summary>
    [PowerForge.Fluent.FluentMutator("TextFallbacks")]
    internal PdfPageBuilder UseTextFallbacks(PdfTextFallbackFeatures features = PdfTextFallbackFeatures.Default) { Options.UseTextFallbacks(features); return this; }
    /// <summary>Registers generated-text fallback fonts from installed system font families without requiring callers to choose PDF font slots.</summary>
    public PdfPageBuilder UseEmbeddedFontFallbacksFromSystem(string? familyNames, int maxFallbackFonts = 2) { Options.UseEmbeddedFontFallbacksFromSystem(familyNames, maxFallbackFonts); return this; }
    /// <summary>Uses caller-supplied TrueType font files for this composed page or section.</summary>
    [PowerForge.Fluent.FluentMutator("FontFamily")]
    internal PdfPageBuilder UseFontFamily(string familyName, byte[] regular, byte[]? bold = null, byte[]? italic = null, byte[]? boldItalic = null) { Options.UseFontFamily(familyName, regular, bold, italic, boldItalic); return this; }
    /// <summary>Uses caller-supplied TrueType font files for this composed page or section.</summary>
    public PdfPageBuilder FontFamily(string familyName, string regularPath, string? boldPath = null, string? italicPath = null, string? boldItalicPath = null) { Options.UseFontFamily(familyName, regularPath, boldPath, italicPath, boldItalicPath); return this; }
    /// <summary>Sets or clears the page-scoped generated text line-break callback used for long unspaced tokens.</summary>
    public PdfPageBuilder TextLineBreaks(Func<string, IReadOnlyList<int>>? callback) { Options.SetTextLineBreaks(callback); return this; }
    /// <summary>Sets or clears the page-scoped generated text hyphenation callback used for long unspaced tokens.</summary>
    public PdfPageBuilder TextHyphenation(OfficeIMO.Drawing.OfficeTextHyphenationCallback? callback) { Options.SetTextHyphenation(callback); return this; }
    /// <summary>Uses or clears an immutable first-party word hyphenation dictionary.</summary>
    public PdfPageBuilder TextHyphenationDictionary(OfficeIMO.Drawing.OfficeTextHyphenationLexicon? dictionary) { Options.UseTextHyphenationDictionary(dictionary); return this; }
    /// <summary>Configures default text style for the page.</summary>
    public PdfPageBuilder DefaultTextStyle(System.Action<PdfTextStyleBuilder> style) { Guard.NotNull(style, nameof(style)); var s = new PdfTextStyleBuilder(Options); style(s); return this; }
    /// <summary>Configures default text style for the page from a reusable text style object.</summary>
    public PdfPageBuilder DefaultTextStyle(PdfTextStyle style) { Guard.NotNull(style, nameof(style)); style.Clone().ApplyTo(Options); return this; }
    /// <summary>Configures the default paragraph style for page paragraphs that do not provide an explicit style.</summary>
    public PdfPageBuilder DefaultParagraphStyle(PdfParagraphStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultParagraphStyle = style; return this; }
    /// <summary>Configures the default table style for page tables that do not provide an explicit style.</summary>
    public PdfPageBuilder DefaultTableStyle(PdfTableStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultTableStyle = style; return this; }
    /// <summary>Configures the default table style for the page from a supported Word table style name.</summary>
    public PdfPageBuilder DefaultTableStyle(string wordTableStyleName) { Options.DefaultTableStyle = PdfTableStyles.FromWordTableStyle(wordTableStyleName); return this; }
    /// <summary>Configures the default style for a built-in heading level on the page.</summary>
    public PdfPageBuilder DefaultHeadingStyle(int level, PdfHeadingStyle style) { Guard.NotNull(style, nameof(style)); Options.SetDefaultHeadingStyle(level, style); return this; }
    /// <summary>Configures the default style for page bullet and numbered lists.</summary>
    public PdfPageBuilder DefaultListStyle(PdfListStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultListStyle = style; return this; }
    /// <summary>Configures the default style for page panel paragraphs.</summary>
    public PdfPageBuilder DefaultPanelStyle(PdfPanelStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultPanelStyle = style; return this; }
    /// <summary>Configures the default style for page horizontal rules.</summary>
    public PdfPageBuilder DefaultHorizontalRuleStyle(PdfHorizontalRuleStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultHorizontalRuleStyle = style; return this; }
    /// <summary>Configures the default style for page images.</summary>
    public PdfPageBuilder DefaultImageStyle(PdfImageStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultImageStyle = style; return this; }
    /// <summary>Configures the default placement style for page drawing objects.</summary>
    public PdfPageBuilder DefaultDrawingStyle(PdfDrawingStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultDrawingStyle = style; return this; }
    /// <summary>Configures the default row/column layout style for the page.</summary>
    public PdfPageBuilder DefaultRowStyle(PdfRowStyle style) { Guard.NotNull(style, nameof(style)); Options.DefaultRowStyle = style; return this; }
    /// <summary>Builds the page content through the universal content receiver.</summary>
    public PdfPageBuilder Content(System.Action<PdfContentBuilder> build) {
        Guard.NotNull(build, nameof(build));
        build(new PdfContentBuilder(_doc));
        return this;
    }
    /// <summary>Adds foreground page content at absolute top-left page coordinates.</summary>
    public PdfPageBuilder Canvas(System.Action<PdfPageCanvas> build) { _doc.Canvas(build); return this; }
    /// <inheritdoc cref="PdfDocument.DeferredCanvas"/>
    internal PdfPageBuilder DeferredCanvas(System.Action<PdfPageCanvas> build) { _doc.DeferredCanvas(build); return this; }
    /// <inheritdoc cref="PdfDocument.RepeatableCanvas"/>
    internal PdfPageBuilder RepeatableCanvas(System.Action<PdfPageCanvas> build, System.Func<bool> isRepeatable, System.Action releaseSource, System.Threading.CancellationToken cancellationToken) {
        _doc.RepeatableCanvas(build, isRepeatable, releaseSource, cancellationToken);
        return this;
    }
    /// <summary>Defines the header layout and content.</summary>
    public PdfPageBuilder Header(System.Action<PdfHeaderBuilder> build) { Guard.NotNull(build, nameof(build)); var h = new PdfHeaderBuilder(_doc, Options); build(h); return this; }
    /// <summary>Defines the footer layout and content.</summary>
    public PdfPageBuilder Footer(System.Action<PdfFooterBuilder> build) { Guard.NotNull(build, nameof(build)); var f = new PdfFooterBuilder(_doc, Options); build(f); return this; }
}
