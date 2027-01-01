namespace OfficeIMO.Pdf;

/// <summary>Reference rectangle used to anchor a floating table.</summary>
public enum PdfTableAnchor {
    /// <summary>The current text frame and vertical flow cursor.</summary>
    Flow,
    /// <summary>The page content rectangle, excluding margins.</summary>
    Margin,
    /// <summary>The entire page rectangle.</summary>
    Page
}

/// <summary>Vertical alignment within the table's anchor rectangle.</summary>
public enum PdfTableVerticalAlignment {
    /// <summary>Align the table's top edge.</summary>
    Top,
    /// <summary>Center the table vertically.</summary>
    Center,
    /// <summary>Align the table's bottom edge.</summary>
    Bottom,
    /// <summary>Top on odd output pages and bottom on even output pages.</summary>
    Inside,
    /// <summary>Bottom on odd output pages and top on even output pages.</summary>
    Outside
}

/// <summary>
/// Immutable placement and text clearance for a floating table. Distances are physical lengths;
/// positive vertical offsets move down the page. Following paragraphs wrap around the table.
/// </summary>
/// <remarks>Deferred tables support top alignment because their total height is not known before streaming their rows.</remarks>
public sealed class PdfTablePosition {
    /// <summary>Creates placement relative to the selected anchor rectangles.</summary>
    public PdfTablePosition(PdfTableAnchor horizontalAnchor = PdfTableAnchor.Margin,
        PdfTableAnchor verticalAnchor = PdfTableAnchor.Flow, OfficeAlignment horizontalAlignment = OfficeAlignment.Left,
        PdfTableVerticalAlignment verticalAlignment = PdfTableVerticalAlignment.Top,
        global::OfficeIMO.OfficeLength horizontalOffset = default, global::OfficeIMO.OfficeLength verticalOffset = default,
        global::OfficeIMO.OfficeLength distanceLeft = default, global::OfficeIMO.OfficeLength distanceRight = default, global::OfficeIMO.OfficeLength distanceTop = default, global::OfficeIMO.OfficeLength distanceBottom = default,
        bool mirrorHorizontalOnEvenPages = false, bool allowOverlap = true) {
        if (horizontalAnchor < PdfTableAnchor.Flow || horizontalAnchor > PdfTableAnchor.Page) throw new ArgumentOutOfRangeException(nameof(horizontalAnchor));
        if (verticalAnchor < PdfTableAnchor.Flow || verticalAnchor > PdfTableAnchor.Page) throw new ArgumentOutOfRangeException(nameof(verticalAnchor));
        if (horizontalAlignment != OfficeAlignment.Left && horizontalAlignment != OfficeAlignment.Center && horizontalAlignment != OfficeAlignment.Right) throw new ArgumentOutOfRangeException(nameof(horizontalAlignment));
        if (verticalAlignment < PdfTableVerticalAlignment.Top || verticalAlignment > PdfTableVerticalAlignment.Outside) throw new ArgumentOutOfRangeException(nameof(verticalAlignment));
        Validate(horizontalOffset.ToPoints(), nameof(horizontalOffset), false);
        Validate(verticalOffset.ToPoints(), nameof(verticalOffset), false);
        Validate(distanceLeft.ToPoints(), nameof(distanceLeft), true);
        Validate(distanceRight.ToPoints(), nameof(distanceRight), true);
        Validate(distanceTop.ToPoints(), nameof(distanceTop), true);
        Validate(distanceBottom.ToPoints(), nameof(distanceBottom), true);
        MirrorHorizontalOnEvenPages = mirrorHorizontalOnEvenPages; AllowOverlap = allowOverlap;
        HorizontalAnchor = horizontalAnchor; VerticalAnchor = verticalAnchor;
        HorizontalAlignment = horizontalAlignment; VerticalAlignment = verticalAlignment;
        HorizontalOffset = horizontalOffset; VerticalOffset = verticalOffset;
        DistanceLeft = distanceLeft; DistanceRight = distanceRight;
        DistanceTop = distanceTop; DistanceBottom = distanceBottom;
    }

    /// <summary>Reverse left/right alignment on even output pages for inside/outside placement.</summary>
    public bool MirrorHorizontalOnEvenPages { get; }
    /// <summary>Whether this table can intersect earlier floating table bounds.</summary>
    public bool AllowOverlap { get; }
    /// <summary>Whether following text wraps around the table. Word frames with no wrapping let text run under them.</summary>
    internal bool WrapsText { get; init; } = true;
    /// <summary>Whether text also stays clear of the sides of the table, so following text continues below it.</summary>
    internal bool ClearsBothSides { get; init; }
    /// <summary>
    /// Whether a table placed against the page or its margins stays whole on its page, as Word keeps a frame:
    /// it moves up rather than past the bottom edge, and the page clips what is taller than itself.
    /// </summary>
    internal bool StaysOnPage { get; init; }
    /// <summary>
    /// Whether a page-anchored table too tall for its page moves up to end at the text area's bottom. Before Word 2013
    /// layout, it keeps its place and runs to the page edge.
    /// </summary>
    internal bool SplitsAtTextBottom { get; init; } = true;
    /// <summary>
    /// Whether text that keeps with the table goes to the next page with it when the table finds no room beside earlier
    /// paragraphs. Before Word 2013 layout, that text stays behind.
    /// </summary>
    internal bool TakesKeptTextAlong { get; init; } = true;
    /// <summary>
    /// The narrowest room beside the table that text uses, in points. Before Word 2013 layout, text goes below a frame that
    /// leaves less than an inch.
    /// </summary>
    internal double MinimumTextWidthBeside { get; init; }
    /// <summary>
    /// Keeps a table placed on the page in one piece there, wherever its place in the text is, and takes it to the next page
    /// when the text that clears it leaves the page. Before Word 2013 layout, the rows that a frame takes out of a table do so.
    /// </summary>
    internal bool StaysWholeOnPage { get; init; }
    /// <summary>
    /// Page-relative left or right alignment places the table in the page margin against the
    /// text area, as Word does for frames, moving it inward only when it would leave the page.
    /// </summary>
    internal bool AlignsInPageMargin { get; init; }
    /// <summary>
    /// Word places and wraps text around a floating table by its outside edges: half the outer
    /// left and right border paint beyond the grid, or 0.75pt on the right of a borderless table,
    /// and keeps at least 0.5pt of horizontal text clearance.
    /// </summary>
    internal bool UsesWordOutsideEdges { get; init; }
    /// <summary>How far the border paint reaches above the table's first row and below its last one, in points.</summary>
    internal (double Top, double Bottom) BorderOutsets { get; private set; }

    /// <summary>Places the table, and keeps text clear of it, by the outside of its top and bottom borders.</summary>
    internal PdfTablePosition WithBorderOutsets(double top, double bottom) {
        var position = (PdfTablePosition)MemberwiseClone();
        position.BorderOutsets = (top, bottom);
        return position;
    }

    /// <summary>Horizontal reference rectangle.</summary>
    public PdfTableAnchor HorizontalAnchor { get; }
    /// <summary>Vertical reference rectangle.</summary>
    public PdfTableAnchor VerticalAnchor { get; }
    /// <summary>Horizontal alignment in the reference rectangle.</summary>
    public OfficeAlignment HorizontalAlignment { get; }
    /// <summary>Vertical alignment in the reference rectangle.</summary>
    public PdfTableVerticalAlignment VerticalAlignment { get; }
    /// <summary>Horizontal offset to the right, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength HorizontalOffset { get; }
    /// <summary>Vertical offset downwards, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength VerticalOffset { get; }
    /// <summary>Text clearance at the left edge, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength DistanceLeft { get; }
    /// <summary>Text clearance at the right edge, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength DistanceRight { get; }
    /// <summary>Text clearance at the top edge, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength DistanceTop { get; }
    /// <summary>Text clearance at the bottom edge, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength DistanceBottom { get; }

    private static void Validate(double value, string name, bool nonNegative) {
        if (double.IsNaN(value) || double.IsInfinity(value) || nonNegative && value < 0)
            throw new ArgumentOutOfRangeException(name);
    }
}
