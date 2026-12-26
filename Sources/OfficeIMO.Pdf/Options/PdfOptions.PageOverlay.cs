namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>
    /// Called once per laid-out page with the rectangles of its anchored runs. The returned overlay can scale the
    /// page's own content and draw items over it in page coordinates, such as Word's markup pane with comment balloons.
    /// Layout can run more than once, so the callback must return the same result for the same input.
    /// </summary>
    internal Func<PdfPageOverlayContext, PdfPageOverlay?>? PageOverlay { get; set; }
}

/// <summary>Where an anchored run was laid out, in unscaled page points measured from the top-left corner.</summary>
internal readonly struct PdfLayoutAnchorRectangle {
    internal PdfLayoutAnchorRectangle(string anchor, double left, double top, double right, double bottom, double lineTop, double lineBottom) {
        Anchor = anchor;
        Left = left;
        Top = top;
        Right = right;
        Bottom = bottom;
        LineTop = lineTop;
        LineBottom = lineBottom;
    }

    internal string Anchor { get; }
    internal double Left { get; }
    internal double Top { get; }
    internal double Right { get; }
    internal double Bottom { get; }
    /// <summary>The line the run stands in, with the paragraph spacing before its first and after its last line.</summary>
    internal double LineTop { get; }
    internal double LineBottom { get; }
}

/// <summary>A laid-out page passed to <see cref="PdfCreateOptions.PageOverlay"/>.</summary>
internal sealed class PdfPageOverlayContext {
    private readonly Func<IReadOnlyList<PdfTextRun>, double, PdfCanvasTextBoxStyle, double> _measureTextBoxHeight;

    internal PdfPageOverlayContext(int pageIndex, double pageWidth, double pageHeight, double marginLeft, double marginRight,
        IReadOnlyList<PdfLayoutAnchorRectangle> anchors, Func<IReadOnlyList<PdfTextRun>, double, PdfCanvasTextBoxStyle, double> measureTextBoxHeight) {
        PageIndex = pageIndex;
        PageWidth = pageWidth;
        PageHeight = pageHeight;
        MarginLeft = marginLeft;
        MarginRight = marginRight;
        Anchors = anchors;
        _measureTextBoxHeight = measureTextBoxHeight;
    }

    /// <summary>Zero-based index of the physical page.</summary>
    internal int PageIndex { get; }
    internal double PageWidth { get; }
    internal double PageHeight { get; }
    /// <summary>The page's body margins.</summary>
    internal double MarginLeft { get; }
    internal double MarginRight { get; }
    /// <summary>Anchored run rectangles on this page, in layout order.</summary>
    internal IReadOnlyList<PdfLayoutAnchorRectangle> Anchors { get; }

    /// <summary>Returns the height a canvas text box of <paramref name="width"/> needs to show all of <paramref name="runs"/>.</summary>
    internal double MeasureTextBoxHeight(IReadOnlyList<PdfTextRun> runs, double width, PdfCanvasTextBoxStyle style) =>
        _measureTextBoxHeight(runs, width, style);
}

/// <summary>What <see cref="PdfCreateOptions.PageOverlay"/> adds to one page.</summary>
internal sealed class PdfPageOverlay {
    internal PdfPageOverlay(double contentScale, double contentLeft, double contentTop, IReadOnlyList<PdfCanvasItem> items) {
        ContentScale = contentScale;
        ContentLeft = contentLeft;
        ContentTop = contentTop;
        Items = items;
    }

    /// <summary>Factor applied to the page's own content; 1 keeps it full size.</summary>
    internal double ContentScale { get; }
    /// <summary>Where the scaled page's top-left corner lands, in page points from the top-left corner.</summary>
    internal double ContentLeft { get; }
    internal double ContentTop { get; }
    /// <summary>Items drawn over the page in unscaled page coordinates.</summary>
    internal IReadOnlyList<PdfCanvasItem> Items { get; }
}
