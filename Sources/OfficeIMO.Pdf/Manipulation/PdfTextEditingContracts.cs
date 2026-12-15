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
    private double? _rotationDegrees;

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

    /// <summary>Baseline rotation in user-space degrees. Null preserves the detected rotation, or makes new text read upright on the displayed page.</summary>
    public double? RotationDegrees {
        get => _rotationDegrees;
        set {
            if (value.HasValue && (double.IsNaN(value.Value) || double.IsInfinity(value.Value))) throw new ArgumentOutOfRangeException(nameof(RotationDegrees), "Text edit rotation must be finite.");
            _rotationDegrees = value;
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
        RotationDegrees = RotationDegrees,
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
    private int[]? _pageNumbers;

    /// <summary>Includes non-Type3 invisible OCR-style text painted with PDF rendering mode 3.</summary>
    public bool IncludeTextRenderingMode3 { get; set; }
    /// <summary>Optional one-based pages to search. Null or empty searches every page.</summary>
    public int[]? PageNumbers {
        get => _pageNumbers is null ? null : (int[])_pageNumbers.Clone();
        set {
            if (value != null && value.Any(static page => page < 1)) throw new ArgumentOutOfRangeException(nameof(PageNumbers), "Search page numbers must be greater than zero.");
            if (value != null && value.Distinct().Count() != value.Length) throw new ArgumentException("Duplicate search pages are not supported.", nameof(PageNumbers));
            _pageNumbers = value is null ? null : (int[])value.Clone();
        }
    }

    internal PdfTextSearchOptions Snapshot() => global::OfficeIMO.OfficeTextSearch.IsRegularExpression(this)
        ? throw new NotSupportedException("PDF text search matches literal text only; OfficeTextMatchMode.RegularExpression is not supported here.")
        : new PdfTextSearchOptions { MatchCase = MatchCase, WholeWords = WholeWords, IncludeTextRenderingMode3 = IncludeTextRenderingMode3, PageNumbers = PageNumbers };
}

/// <summary>One located text occurrence in PDF user space.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfTextMatch {
    internal PdfTextMatch(int pageNumber, string text, double x, double y, double width, double height, double fontSize, PdfStandardFont suggestedFont, string? sourceFont, global::OfficeIMO.OfficeColor color, double rotationDegrees, PdfSelectionQuad visualBounds, bool usesTextRenderingMode3 = false, IReadOnlyList<PdfSelectionQuad>? visualLineBounds = null) {
        PageNumber = pageNumber; Text = text; X = x; Y = y; Width = width; Height = height; FontSize = fontSize; SuggestedFont = suggestedFont; SourceFont = sourceFont; Color = color; RotationDegrees = rotationDegrees;
        IsTextRenderingMode3 = usesTextRenderingMode3;
        VisualBounds = visualBounds;
        VisualLineBounds = new ReadOnlyCollection<PdfSelectionQuad>(visualLineBounds is { Count: > 0 } ? visualLineBounds.ToArray() : new[] { visualBounds });
    }

    /// <summary>One-based page number.</summary>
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
    /// <summary>Source font size.</summary>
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
