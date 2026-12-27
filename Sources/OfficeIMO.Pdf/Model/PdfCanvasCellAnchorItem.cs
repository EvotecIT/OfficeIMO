namespace OfficeIMO.Pdf;

/// <summary>The part of a table cell a drawing is placed across.</summary>
internal enum PdfCellAnchorFrame {
    /// <summary>The cell between its margins.</summary>
    Content,
    /// <summary>The whole cell inside its borders.</summary>
    Cell,
    LeftMargin,
    RightMargin
}

/// <summary>
/// Where a drawing stands in its table cell. The drawing's own offsets are measured from the start of the frame and from
/// its paragraph, or with <see cref="FromContentTop"/> from the top of the cell's content.
/// </summary>
internal sealed record PdfCellAnchor {
    internal PdfCellAnchorFrame Frame { get; init; }
    /// <summary>The share of the frame's free room to the left of an aligned drawing, or null for one at an offset.</summary>
    internal double? Alignment { get; init; }
    internal bool FromContentTop { get; init; }
    /// <summary>The drawing is placed on the page and only its paragraph's row decides which page that is.</summary>
    internal bool OutsideCell { get; init; }
    internal double Width { get; init; }
    /// <summary>The room the drawing's effects take around it, which stays in the cell with it.</summary>
    internal double ExtentLeft { get; init; }
    internal double ExtentTop { get; init; }
    internal double ExtentRight { get; init; }
}

/// <summary>Places drawings that are anchored in a table cell once the size of the cell is known.</summary>
internal sealed class PdfCanvasCellAnchorItem : PdfCanvasItem {
    internal PdfCanvasCellAnchorItem(PdfCanvasItem item, PdfCellAnchor anchor) : base(0D, 0D) {
        Items = new[] { item };
        Anchor = anchor;
    }

    internal IReadOnlyList<PdfCanvasItem> Items { get; }
    internal PdfCellAnchor Anchor { get; }
    /// <summary>The drawing when text wraps around it. Such a drawing does not leave its cell.</summary>
    internal PdfCanvasAnchoredImageItem? Wrapped => Items[0] is PdfCanvasAnchoredImageItem { Exclusion: not null } wrapped ? wrapped : null;
}
