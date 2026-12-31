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
    /// For a frame that resizes to its content, returns what depends on its size: the background painted under it, whose lower
    /// edge and clip follow the content, and the insets of its text. It is called with the final width and height.
    /// </summary>
    internal Func<double, double, PdfFittedFrame>? Fit { get; init; }

    /// <summary>The space a frame that resizes to its content keeps below it, taken from the stored size as Word does.</summary>
    internal double StoredBottomInset { get; init; }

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
    internal double FitHeight(double contentHeight) => Y - ClipY + contentHeight + StoredBottomInset;

    /// <summary>How far such a frame moves down from its stored place.</summary>
    internal double FitOffset(double contentHeight) =>
        GrowingFrameTurn == 0D ? (StoredFrameHeight - FitHeight(contentHeight)) * HeightAnchor : 0D;

    /// <summary>How far a turned frame moves, in the coordinates of the canvas that turns it, to grow from its stored place.</summary>
    internal (double X, double Y) TurnedGrowthMove(double contentHeight) {
        // The center of the grown frame is half the growth lower or, for a frame that lies on its side, further right.
        // The move is that offset turned back, less the offset that the growth itself gives the center.
        double offset = Math.Max(0D, FitHeight(contentHeight) - StoredFrameHeight) / 2D;
        double angle = GrowingFrameTurn * Math.PI / 180D;
        return LiesOnSide ? (offset * Math.Cos(angle), offset * (-Math.Sin(angle) - 1D))
            : (offset * Math.Sin(angle), offset * (Math.Cos(angle) - 1D));
    }

    /// <summary>Whether the turn lays the frame nearer to its side than upright.</summary>
    internal bool LiesOnSide => Math.Abs(GrowingFrameTurn % 180D) is >= 45D and < 135D;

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
        return WithFrame(X + shift, Y, width, ClipX + shift, ClipWidth + change);
    }

    /// <summary>Moves the content to the insets of the resized frame, or returns this frame when they are the ones it has.</summary>
    internal PdfCanvasFlowItem WithInsets(PdfFittedFrame fitted) {
        double x = ClipX + fitted.LeftInset, y = ClipY + fitted.TopInset;
        double width = Math.Max(1D, ClipWidth - fitted.LeftInset - fitted.RightInset);
        // Lines that do not wrap keep their width.
        if (UnwrappedAnchor != null) width = Math.Max(width, Width);
        return Math.Abs(x - X) < 0.001D && Math.Abs(y - Y) < 0.001D && Math.Abs(width - Width) < 0.02D ? this : WithFrame(x, y, width, ClipX, ClipWidth);
    }

    /// <summary>The same frame at another place.</summary>
    internal PdfCanvasFlowItem MovedBy(double x, double y) => WithFrame(X + x, Y + y, Width, ClipX + x, ClipWidth, ClipY + y);

    private PdfCanvasFlowItem WithFrame(double x, double y, double width, double clipX, double clipWidth, double? clipY = null) =>
        new(Blocks, x, y, width, Height, clipX, clipY ?? ClipY, clipWidth, ClipHeight) {
            Fit = Fit, StoredBottomInset = StoredBottomInset, ContentAlignment = ContentAlignment, ContentRunsOver = ContentRunsOver,
            UnwrappedAnchor = UnwrappedAnchor, GrowingFrameTurn = GrowingFrameTurn, StoredFrameHeight = StoredFrameHeight, HeightAnchor = HeightAnchor
        };
}

/// <summary>What a frame has at one size: the shape or drawing that is its background, if any, and the insets of its text.</summary>
internal sealed record PdfFittedFrame(OfficeIMO.Drawing.OfficeShape? Shape, OfficeIMO.Drawing.OfficeDrawing? Drawing,
    double LeftInset, double TopInset, double RightInset);

public sealed partial class PdfPageCanvas {
    /// <summary>
    /// Adds flow blocks laid out in the content rectangle (measured from the page top) and clipped to
    /// the outer rectangle. The surrounding flow keeps its position.
    /// </summary>
    internal PdfPageCanvas PlacedFlow(IReadOnlyList<IPdfBlock> blocks, double x, double y, double width, double height,
        double clipX, double clipY, double clipWidth, double clipHeight,
        Func<double, double, PdfFittedFrame>? fit = null, double storedBottomInset = 0D,
        double contentAlignment = 0D, double? unwrappedAnchor = null, double growingFrameTurn = 0D, double storedFrameHeight = 0D,
        double heightAnchor = 0D, bool contentRunsOver = false) {
        Guard.NotNull(blocks, nameof(blocks));
        if (!IsFinite(x) || !IsFinite(y) || !IsFinite(clipX) || !IsFinite(clipY) ||
            !(width > 0D) || !(height > 0D) || !(clipWidth > 0D) || !(clipHeight > 0D) ||
            !IsFinite(width) || !IsFinite(height) || !IsFinite(clipWidth) || !IsFinite(clipHeight))
            throw new ArgumentOutOfRangeException(nameof(width), "A placed flow needs finite, positive rectangles.");
        _items.Add(new PdfCanvasFlowItem(blocks, x, y, width, height, clipX, clipY, clipWidth, clipHeight) {
            Fit = fit,
            StoredBottomInset = IsFinite(storedBottomInset) ? Math.Max(0D, storedBottomInset) : 0D,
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
