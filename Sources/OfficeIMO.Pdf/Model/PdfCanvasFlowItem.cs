namespace OfficeIMO.Pdf;

/// <summary>
/// Lays out ordinary flow content inside a fixed rectangle, as a positioned text frame does.
/// The frame paints at its rectangle and takes no room in the surrounding flow; content outside
/// the clip rectangle is not painted.
/// </summary>
internal sealed class PdfCanvasFlowItem : PdfCanvasItem {
    internal PdfCanvasFlowItem(IReadOnlyList<IPdfBlock> blocks, double x, double y, double width, double height,
        double clipX, double clipY, double clipWidth, double clipHeight) : base(x, y) {
        Blocks = blocks;
        Width = width;
        Height = height;
        ClipX = clipX;
        ClipY = clipY;
        ClipWidth = clipWidth;
        ClipHeight = clipHeight;
    }

    internal IReadOnlyList<IPdfBlock> Blocks { get; }
    internal double Width { get; }
    internal double Height { get; }
    internal double ClipX { get; }
    internal double ClipY { get; }
    internal double ClipWidth { get; }
    internal double ClipHeight { get; }

    /// <summary>
    /// An optional rectangle painted under the frame at the clip rectangle. It grows downward with the
    /// content, as a box that resizes to fit its text does, and the clip grows with it.
    /// </summary>
    internal OfficeIMO.Drawing.OfficeShape? GrowingBackground { get; init; }

    /// <summary>The space the growing background keeps below the content.</summary>
    internal double GrowingBackgroundBottomInset { get; init; }

    /// <summary>
    /// The share of the content rectangle's free height placed above the content: 0 keeps it at the top,
    /// 0.5 centres it and 1 places it at the bottom. Content taller than the rectangle overflows evenly
    /// the same way.
    /// </summary>
    internal double ContentAlignment { get; init; }

    /// <summary>
    /// Set for a frame that takes the width of its lines instead of wrapping them: the share of the width
    /// change that moves its left edge. 0 keeps the left edge, 0.5 the centre and 1 the right edge.
    /// </summary>
    internal double? UnwrappedAnchor { get; init; }

    internal PdfCanvasFlowItem WithContentWidth(double width) {
        double change = width - Width;
        double shift = -change * (UnwrappedAnchor ?? 0D);
        return new PdfCanvasFlowItem(Blocks, X + shift, Y, width, Height, ClipX + shift, ClipY, ClipWidth + change, ClipHeight) {
            GrowingBackground = GrowingBackground, GrowingBackgroundBottomInset = GrowingBackgroundBottomInset, ContentAlignment = ContentAlignment
        };
    }
}

public sealed partial class PdfPageCanvas {
    /// <summary>
    /// Adds flow blocks laid out in the content rectangle (measured from the page top) and clipped to
    /// the outer rectangle. The surrounding flow keeps its position.
    /// </summary>
    internal PdfPageCanvas PlacedFlow(IReadOnlyList<IPdfBlock> blocks, double x, double y, double width, double height,
        double clipX, double clipY, double clipWidth, double clipHeight,
        OfficeIMO.Drawing.OfficeShape? growingBackground = null, double growingBackgroundBottomInset = 0D,
        double contentAlignment = 0D, double? unwrappedAnchor = null) {
        Guard.NotNull(blocks, nameof(blocks));
        if (!IsFinite(x) || !IsFinite(y) || !IsFinite(clipX) || !IsFinite(clipY) ||
            !(width > 0D) || !(height > 0D) || !(clipWidth > 0D) || !(clipHeight > 0D) ||
            !IsFinite(width) || !IsFinite(height) || !IsFinite(clipWidth) || !IsFinite(clipHeight))
            throw new ArgumentOutOfRangeException(nameof(width), "A placed flow needs finite, positive rectangles.");
        _items.Add(new PdfCanvasFlowItem(blocks, x, y, width, height, clipX, clipY, clipWidth, clipHeight) {
            GrowingBackground = growingBackground,
            GrowingBackgroundBottomInset = IsFinite(growingBackgroundBottomInset) ? Math.Max(0D, growingBackgroundBottomInset) : 0D,
            ContentAlignment = IsFinite(contentAlignment) ? Math.Min(1D, Math.Max(0D, contentAlignment)) : 0D,
            UnwrappedAnchor = unwrappedAnchor
        });
        return this;

        static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }
}
