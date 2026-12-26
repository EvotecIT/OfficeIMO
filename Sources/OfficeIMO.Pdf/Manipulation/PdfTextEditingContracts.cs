using System.Collections.ObjectModel;

namespace OfficeIMO.Pdf;

/// <summary>A rectangular page region in PDF user space, measured from the page bottom-left.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfPageRegion {
    /// <summary>Creates a page region.</summary>
    public PdfPageRegion(int pageNumber, double x, double y, double width, double height) {
        if (pageNumber < 1) throw new ArgumentOutOfRangeException(nameof(pageNumber), "Page number must be greater than zero.");
        ValidateFinite(x, nameof(x));
        ValidateFinite(y, nameof(y));
        ValidatePositive(width, nameof(width));
        ValidatePositive(height, nameof(height));
        PageNumber = pageNumber;
        X = x;
        Y = y;
        Width = width;
        Height = height;
    }

    /// <summary>One-based page number.</summary>
    public int PageNumber { get; }
    /// <summary>Left coordinate in page user-space units.</summary>
    public double X { get; }
    /// <summary>Bottom coordinate in page user-space units.</summary>
    public double Y { get; }
    /// <summary>Width in page user-space units.</summary>
    public double Width { get; }
    /// <summary>Height in page user-space units.</summary>
    public double Height { get; }
    /// <summary>Right coordinate in page user-space units.</summary>
    public double Right => X + Width;
    /// <summary>Top coordinate in page user-space units.</summary>
    public double Top => Y + Height;

    internal PdfRedactionArea ToRedactionArea() => new PdfRedactionArea(PageNumber, X, Y, Width, Height);

    private static void ValidateFinite(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, "Coordinate must be finite.");
    }

    private static void ValidatePositive(double value, string name) {
        if (value <= 0D || double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, "Dimension must be finite and greater than zero.");
    }
}

/// <summary>Controls horizontal fitting for text added to or replacing a bounded page region.</summary>
public enum PdfTextRegionWidthPolicy {
    /// <summary>Preserves the resolved font size even when a line exceeds the region's baseline extent.</summary>
    PreserveFontSize,
    /// <summary>Rejects the edit before mutation when a line exceeds the region's baseline extent.</summary>
    RejectOverflow,
    /// <summary>Reduces the resolved font size to fit every line, subject to <see cref="PdfTextEditOptions.MinFontSize"/>.</summary>
    ShrinkToFit
}

/// <summary>Style and bounded-layout overrides for existing-page text editing. Null style values preserve detected style when possible.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextEditOptions {
    private PdfStandardFont? _font;
    private double? _fontSize;
    private double _minimumFontSize = 6D;
    private PdfTextRegionWidthPolicy _regionWidthPolicy;
    private double? _rotation;

    /// <summary>
    /// Explicit Standard 14 substitute. Null reuses a supported embedded source font when its
    /// existing Unicode map covers the text, otherwise uses the detected standard substitute;
    /// new text defaults to Helvetica. Missing glyphs in a reusable subset require an explicit font.
    /// </summary>
    public PdfStandardFont? Font {
        get => _font;
        set {
            if (value.HasValue) Guard.StandardFont(value.Value, nameof(Font), "Text edit font must be a supported standard PDF font.");
            _font = value;
        }
    }

    /// <summary>Font size in page user-space units. Null preserves the detected size or uses 12 points for new text.</summary>
    public double? FontSize {
        get => _fontSize;
        set {
            if (value.HasValue && (value.Value <= 0D || double.IsNaN(value.Value) || double.IsInfinity(value.Value))) throw new ArgumentOutOfRangeException(nameof(FontSize), "Text edit font size must be finite and greater than zero.");
            _fontSize = value;
        }
    }

    /// <summary>Text color. Null preserves the detected color or uses black for new text.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; set; }

    /// <summary>Clockwise baseline rotation in degrees, measured in page user space before the page's own rotation is applied. Null preserves the detected rotation, or makes new text read upright on the displayed page.</summary>
    public double? Rotation {
        get => _rotation;
        set {
            if (value.HasValue && (double.IsNaN(value.Value) || double.IsInfinity(value.Value))) throw new ArgumentOutOfRangeException(nameof(Rotation), "Text edit rotation must be finite.");
            _rotation = value;
        }
    }

    /// <summary>
    /// Allows editing non-Type3 text painted with PDF rendering mode 3 while preserving that
    /// invisible rendering mode. Other invisible or clipping text modes remain unsupported.
    /// </summary>
    public bool AllowTextRenderingMode3 { get; set; }

    /// <summary>
    /// Horizontal width policy for added or replaced text. Match-based replacement measures the
    /// original occurrence bounds and fits only the replacement fragment; unmatched text retains its size.
    /// </summary>
    public PdfTextRegionWidthPolicy RegionWidthPolicy {
        get => _regionWidthPolicy;
        set {
            if (value is < PdfTextRegionWidthPolicy.PreserveFontSize or > PdfTextRegionWidthPolicy.ShrinkToFit) throw new ArgumentOutOfRangeException(nameof(RegionWidthPolicy), "Text region width policy is undefined.");
            _regionWidthPolicy = value;
        }
    }

    /// <summary>Smallest font size permitted when <see cref="RegionWidthPolicy"/> is <see cref="PdfTextRegionWidthPolicy.ShrinkToFit"/>.</summary>
    public double MinFontSize {
        get => _minimumFontSize;
        set {
            if (value <= 0D || double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(nameof(MinFontSize), "Minimum text edit font size must be finite and greater than zero.");
            _minimumFontSize = value;
        }
    }

    internal PdfTextEditOptions Snapshot() => new PdfTextEditOptions {
        Font = Font,
        FontSize = FontSize,
        Color = Color,
        Rotation = Rotation,
        AllowTextRenderingMode3 = AllowTextRenderingMode3,
        RegionWidthPolicy = RegionWidthPolicy,
        MinFontSize = MinFontSize
    };
}

/// <summary>Text and dominant style detected inside a page region.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfRegionText {
    internal PdfRegionText(string text, IReadOnlyList<PdfTextSpan> spans, PdfStandardFont suggestedFont, string? sourceFont, double fontSize, global::OfficeIMO.OfficeColor color, double rotationDegrees, double baselineX, double baselineY) {
        Text = text;
        Spans = new ReadOnlyCollection<PdfTextSpan>(spans.ToArray());
        SuggestedFont = suggestedFont;
        SourceFont = sourceFont;
        FontSize = fontSize;
        Color = color;
        RotationDegrees = rotationDegrees;
        BaselineX = baselineX;
        BaselineY = baselineY;
    }

    /// <summary>Text assembled in visual line order.</summary>
    public string Text { get; }
    /// <summary>Source spans selected by the region.</summary>
    public IReadOnlyList<PdfTextSpan> Spans { get; }
    /// <summary>Closest standard PDF font for replacement text.</summary>
    public PdfStandardFont SuggestedFont { get; }
    /// <summary>Original PDF base-font name when available.</summary>
    public string? SourceFont { get; }
    /// <summary>Dominant font size in page user-space units.</summary>
    public double FontSize { get; }
    /// <summary>Dominant text color.</summary>
    public global::OfficeIMO.OfficeColor Color { get; }
    /// <summary>Dominant baseline rotation in degrees.</summary>
    public double RotationDegrees { get; }
    /// <summary>Baseline X coordinate used for style-preserving replacement.</summary>
    public double BaselineX { get; }
    /// <summary>Baseline Y coordinate used for style-preserving replacement.</summary>
    public double BaselineY { get; }
}

/// <summary>Controls document text searching. <see cref="global::OfficeIMO.OfficeTextSearchOptions.MatchCase"/> and <see cref="global::OfficeIMO.OfficeTextSearchOptions.WholeWords"/> follow the shared defaults: case-insensitive, partial-word matching.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextSearchOptions : global::OfficeIMO.OfficeTextSearchOptions {
    /// <summary>Includes non-Type3 invisible OCR-style text painted with PDF rendering mode 3.</summary>
    public bool IncludeTextRenderingMode3 { get; set; }
    /// <summary>Pages to search; null searches every page. A page selected more than once is searched once.</summary>
    public OfficePageSelector? PageSelector { get; set; }
    /// <summary>
    /// Which parts of the document to search. The default is the page text only. Replacing text works on page text, so it rejects other sources.
    /// </summary>
    public PdfTextSearchSources Sources {
        get => _sources;
        set => _sources = value != 0 && (value & ~(PdfTextSearchSources.PageText | PdfTextSearchSources.AnnotationText | PdfTextSearchSources.FormFieldValues)) == 0
            ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "Choose at least one known text source.");
    }
    private PdfTextSearchSources _sources = PdfTextSearchSources.PageText;

    internal PdfTextSearchOptions Snapshot() => global::OfficeIMO.OfficeTextSearch.IsRegularExpression(this)
        ? throw new NotSupportedException("PDF text search matches literal text only; OfficeTextMatchMode.RegularExpression is not supported here.")
        : new PdfTextSearchOptions { MatchCase = MatchCase, WholeWords = WholeWords, IncludeTextRenderingMode3 = IncludeTextRenderingMode3, PageSelector = PageSelector, Sources = Sources };
}

/// <summary>One located text occurrence in PDF user space.</summary>
/// <remarks>The bounds of a match in an annotation or form field are those of the whole annotation or field. Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfTextMatch {
    internal PdfTextMatch(int pageNumber, string text, double x, double y, double width, double height, double fontSize, PdfStandardFont suggestedFont, string? sourceFont, global::OfficeIMO.OfficeColor color, double rotationDegrees, PdfSelectionQuad visualBounds, bool usesTextRenderingMode3 = false, IReadOnlyList<PdfSelectionQuad>? visualLineBounds = null) {
        PageNumber = pageNumber; Text = text; X = x; Y = y; Width = width; Height = height; FontSize = fontSize; SuggestedFont = suggestedFont; SourceFont = sourceFont; Color = color; RotationDegrees = rotationDegrees;
        IsTextRenderingMode3 = usesTextRenderingMode3;
        VisualBounds = visualBounds;
        VisualLineBounds = new ReadOnlyCollection<PdfSelectionQuad>(visualLineBounds is { Count: > 0 } ? visualLineBounds.ToArray() : new[] { visualBounds });
    }

    internal PdfTextMatch(PdfReadPage page, int pageNumber, string text, PdfAnnotation annotation)
        : this(page, pageNumber, text, annotation.X1, annotation.Y1, annotation.X2, annotation.Y2,
            annotation.EffectiveFontSize ?? 0D, annotation.EffectiveTextColor ?? global::OfficeIMO.OfficeColor.Black) {
        Source = PdfTextSearchSources.AnnotationText;
        Annotation = annotation;
    }

    internal PdfTextMatch(PdfReadPage? page, int pageNumber, string text, PdfFormField field, PdfFormWidget? widget)
        : this(page, pageNumber, text, widget?.X1 ?? 0D, widget?.Y1 ?? 0D, widget?.X2 ?? 0D, widget?.Y2 ?? 0D, 0D, global::OfficeIMO.OfficeColor.Black) {
        Source = PdfTextSearchSources.FormFieldValues;
        FormField = field;
    }

    private PdfTextMatch(PdfReadPage? page, int pageNumber, string text, double x1, double y1, double x2, double y2, double fontSize, global::OfficeIMO.OfficeColor color)
        : this(pageNumber, text, x1 - (page?.GetPageBoundaryOrigin().X ?? 0D), y1 - (page?.GetPageBoundaryOrigin().Y ?? 0D), x2 - x1, y2 - y1,
            fontSize, PdfStandardFont.Helvetica, null, color, 0D, ToVisualBounds(page, x1, y1, x2, y2)) {
    }

    private static PdfSelectionQuad ToVisualBounds(PdfReadPage? page, double x1, double y1, double x2, double y2) {
        PdfVisualBounds visual = page?.TransformBoundsToVisual(x1, y1, x2, y2) ?? default;
        return new PdfSelectionQuad(
            new PdfSelectionPoint(visual.Left, visual.Top), new PdfSelectionPoint(visual.Right, visual.Top),
            new PdfSelectionPoint(visual.Right, visual.Bottom), new PdfSelectionPoint(visual.Left, visual.Bottom));
    }

    /// <summary>The part of the document that holds the text.</summary>
    public PdfTextSearchSources Source { get; } = PdfTextSearchSources.PageText;
    /// <summary>The annotation that holds the text, or null for other sources.</summary>
    public PdfAnnotation? Annotation { get; }
    /// <summary>The form field that holds the text, or null for other sources.</summary>
    public PdfFormField? FormField { get; }
    /// <summary>One-based page number, or 0 for a form field that no page shows.</summary>
    public int PageNumber { get; }
    /// <summary>Matched text as searched: whitespace runs and line breaks read as single spaces, and a word hyphenated at a line end reads either joined or with its hyphen.</summary>
    public string Text { get; }
    /// <summary>Left coordinate in page user-space units. <see cref="X"/>, <see cref="Y"/>, <see cref="Width"/>, and <see cref="Height"/> bound the whole occurrence, including every line of a wrapped occurrence.</summary>
    public double X { get; }
    /// <summary>Bottom coordinate in page user-space units.</summary>
    public double Y { get; }
    /// <summary>Width in page user-space units.</summary>
    public double Width { get; }
    /// <summary>Height in page user-space units.</summary>
    public double Height { get; }
    /// <summary>Source font size, or 0 when an annotation or form field does not give one.</summary>
    public double FontSize { get; }
    /// <summary>Closest standard PDF font for replacement text.</summary>
    public PdfStandardFont SuggestedFont { get; }
    /// <summary>Original PDF base-font name when available.</summary>
    public string? SourceFont { get; }
    /// <summary>Source text color.</summary>
    public global::OfficeIMO.OfficeColor Color { get; }
    /// <summary>Source baseline rotation.</summary>
    public double RotationDegrees { get; }
    /// <summary>True when the occurrence includes OCR-style text painted with rendering mode 3.</summary>
    public bool IsTextRenderingMode3 { get; }

    /// <summary>Axis-aligned occurrence bounds in rendered top-left page coordinates, including the effective page box, page rotation, and user-unit scale.</summary>
    public PdfSelectionQuad VisualBounds { get; }

    /// <summary>Per-line occurrence bounds in rendered top-left page coordinates, in reading order. An occurrence that wraps across lines has one entry per line segment; a single-line occurrence has one entry equal to <see cref="VisualBounds"/>.</summary>
    public IReadOnlyList<PdfSelectionQuad> VisualLineBounds { get; }
}

/// <summary>Evidence of an existing-page text edit applied to a document.</summary>
public sealed class PdfTextEditResult {
    internal PdfTextEditResult(PdfDocument document, int affectedCount, IEnumerable<string>? warnings = null) {
        Document = document;
        AffectedCount = affectedCount;
        Warnings = new ReadOnlyCollection<string>((warnings ?? Array.Empty<string>()).Distinct(StringComparer.Ordinal).ToArray());
    }

    /// <summary>The edited document, which is the same instance the edit was applied to.</summary>
    internal PdfDocument Document { get; }
    /// <summary>Number of source spans or search occurrences affected.</summary>
    public int AffectedCount { get; }
    /// <summary>Compatibility or substitution warnings.</summary>
    public IReadOnlyList<string> Warnings { get; }
}
