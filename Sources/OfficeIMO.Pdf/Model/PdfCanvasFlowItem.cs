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
    /// An optional rectangle painted under the frame at the clip rectangle. Its lower edge follows
    /// the content, as in a box that resizes to fit its text, and the clip goes with it.
    /// </summary>
    internal OfficeIMO.Drawing.OfficeShape? GrowingBackground { get; init; }

    /// <summary>Draws the growing background at its final size, for one that a picture fills. Without it the shape itself is painted.</summary>
    internal Func<OfficeIMO.Drawing.OfficeShape, OfficeIMO.Drawing.OfficeDrawing>? GrowingBackgroundScene { get; init; }

    /// <summary>The space the growing background keeps below the content.</summary>
    internal double GrowingBackgroundBottomInset { get; init; }

    /// <summary>
    /// The clockwise turn in degrees that the surrounding canvas gives the frame about the center of its stored height, for
    /// a frame that grows with its content. The frame is moved so that it turns about the center of its grown height, which
    /// keeps its upper edge in place, or its left edge when the turn lays it on its side, as Word does.
    /// </summary>
    internal double GrowingFrameTurn { get; init; }

    /// <summary>The stored height that the surrounding canvas turns, measured from the top of the clip rectangle.</summary>
    internal double StoredFrameHeight { get; init; }

    /// <summary>
    /// The share of the change from the stored height to the height of the content that moves the upper edge of a frame that
    /// resizes to its content. 0 keeps the upper edge, 0.5 the centre and 1 the lower edge. A turned frame does not use it.
    /// </summary>
    internal double HeightAnchor { get; init; }

    /// <summary>The height of a frame that resizes to content of the given height.</summary>
    internal double FitHeight(double contentHeight) => Y - ClipY + contentHeight + GrowingBackgroundBottomInset;

    /// <summary>How far such a frame moves down from its stored place.</summary>
    internal double FitOffset(double contentHeight) =>
        GrowingFrameTurn == 0D ? (StoredFrameHeight - FitHeight(contentHeight)) * HeightAnchor : 0D;

    /// <summary>
    /// The share of the content rectangle's free height placed above the content: 0 keeps it at the top,
    /// 0.5 centres it and 1 places it at the bottom. Content taller than the rectangle starts at
    /// its top and overflows downward.
    /// </summary>
    internal double ContentAlignment { get; init; }

    /// <summary>Whether content that is taller than the rectangle runs over it on the sides that its alignment gives, and is not clipped.</summary>
    internal bool ContentRunsOver { get; init; }

    /// <summary>
    /// Set for a frame that takes the width of its lines instead of wrapping them: the share of the width
    /// change that moves its left edge. 0 keeps the left edge, 0.5 the centre and 1 the right edge.
    /// </summary>
    internal double? UnwrappedAnchor { get; init; }

    internal PdfCanvasFlowItem WithContentWidth(double width) {
        double change = width - Width;
        double shift = -change * (UnwrappedAnchor ?? 0D);
        return new PdfCanvasFlowItem(Blocks, X + shift, Y, width, Height, ClipX + shift, ClipY, ClipWidth + change, ClipHeight) {
            GrowingBackground = GrowingBackground, GrowingBackgroundScene = GrowingBackgroundScene, GrowingBackgroundBottomInset = GrowingBackgroundBottomInset, ContentAlignment = ContentAlignment, ContentRunsOver = ContentRunsOver,
            GrowingFrameTurn = GrowingFrameTurn, StoredFrameHeight = StoredFrameHeight, HeightAnchor = HeightAnchor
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
        double contentAlignment = 0D, double? unwrappedAnchor = null, double growingFrameTurn = 0D, double storedFrameHeight = 0D,
        double heightAnchor = 0D, bool contentRunsOver = false,
        Func<OfficeIMO.Drawing.OfficeShape, OfficeIMO.Drawing.OfficeDrawing>? growingBackgroundScene = null) {
        Guard.NotNull(blocks, nameof(blocks));
        if (!IsFinite(x) || !IsFinite(y) || !IsFinite(clipX) || !IsFinite(clipY) ||
            !(width > 0D) || !(height > 0D) || !(clipWidth > 0D) || !(clipHeight > 0D) ||
            !IsFinite(width) || !IsFinite(height) || !IsFinite(clipWidth) || !IsFinite(clipHeight))
            throw new ArgumentOutOfRangeException(nameof(width), "A placed flow needs finite, positive rectangles.");
        _items.Add(new PdfCanvasFlowItem(blocks, x, y, width, height, clipX, clipY, clipWidth, clipHeight) {
            GrowingBackground = growingBackground,
            GrowingBackgroundScene = growingBackgroundScene,
            GrowingBackgroundBottomInset = IsFinite(growingBackgroundBottomInset) ? Math.Max(0D, growingBackgroundBottomInset) : 0D,
            ContentAlignment = IsFinite(contentAlignment) ? Math.Min(1D, Math.Max(0D, contentAlignment)) : 0D,
            ContentRunsOver = contentRunsOver,
            UnwrappedAnchor = unwrappedAnchor,
            GrowingFrameTurn = IsFinite(growingFrameTurn) ? growingFrameTurn : 0D,
            StoredFrameHeight = IsFinite(storedFrameHeight) ? storedFrameHeight : 0D,
            HeightAnchor = heightAnchor
        });
        return this;

        static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }
}
