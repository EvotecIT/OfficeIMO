namespace OfficeIMO.Pdf;

/// <summary>Defers a canvas's paragraph-relative vertical origin until its first line is laid out.</summary>
internal sealed class PdfCanvasParagraphAnchorItem : PdfCanvasItem {
    internal PdfCanvasParagraphAnchorItem(IReadOnlyList<PdfCanvasItem> items, bool fromFirstLine = false, int lineCharacter = 0) : base(0D, 0D) {
        Items = items;
        FromFirstLine = fromFirstLine;
        LineCharacter = lineCharacter;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }

    /// <summary>Measures from the first line instead of from above the paragraph's space before.</summary>
    internal bool FromFirstLine { get; }

    /// <summary>
    /// The paragraph character whose line the drawing is measured from, counted from one over visible characters, inline
    /// objects and line breaks; white space does not count. Zero stands for the first line.
    /// </summary>
    internal int LineCharacter { get; }
}

/// <summary>Defers a margin-relative canvas's horizontal origin until its anchor page is laid out.</summary>
internal sealed class PdfCanvasMarginAnchorItem : PdfCanvasItem {
    internal PdfCanvasMarginAnchorItem(IReadOnlyList<PdfCanvasItem> items, double authoredLeftMargin) : base(0D, 0D) {
        Items = items;
        AuthoredLeftMargin = authoredLeftMargin;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }
    internal double AuthoredLeftMargin { get; }
    /// <summary>The items move with the first line of their paragraph when earlier drawings or tables push it aside.</summary>
    internal bool FollowsLine { get; init; }
    internal PdfTextColumnAnchor? Column { get; init; }
}

/// <summary>
/// Marks a drawing placed as if the text had a single column between the page's margins, which moves to the column that its
/// paragraph comes to stand in. An aligned drawing takes a share of the difference between the two widths.
/// </summary>
internal sealed record PdfTextColumnAnchor(double WidthShare, double AuthoredWidth);

/// <summary>
/// How a drawing placed between the page's stored margins moves when a tall header or footer narrows the room for the body:
/// the shares of the growth at the top and at the bottom, counted down the page.
/// </summary>
internal sealed record PdfVerticalMarginAnchor(double TopShare, double BottomShare, double AuthoredTop, double AuthoredBottom);

/// <summary>Defers the part of a canvas's vertical origin that depends on the margins its page ends up with.</summary>
internal sealed class PdfCanvasVerticalMarginAnchorItem : PdfCanvasItem {
    internal PdfCanvasVerticalMarginAnchorItem(IReadOnlyList<PdfCanvasItem> items, PdfVerticalMarginAnchor anchor) : base(0D, 0D) {
        Items = items;
        Anchor = anchor;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }
    internal PdfVerticalMarginAnchor Anchor { get; }
}

/// <summary>Paints anchored drawing content above all text of its story on its final page.</summary>
internal sealed class PdfCanvasInFrontOfTextItem : PdfCanvasItem {
    internal PdfCanvasInFrontOfTextItem(IReadOnlyList<PdfCanvasItem> items, long zOrder) : base(0D, 0D) {
        Items = items;
        ZOrder = zOrder;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }
    internal long ZOrder { get; }
}

/// <summary>Paints anchored drawing content below all body text on its final page.</summary>
internal sealed class PdfCanvasBehindTextItem : PdfCanvasItem {
    internal PdfCanvasBehindTextItem(IReadOnlyList<PdfCanvasItem> items, long zOrder) : base(0D, 0D) {
        Items = items;
        ZOrder = zOrder;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }
    internal long ZOrder { get; }
}
