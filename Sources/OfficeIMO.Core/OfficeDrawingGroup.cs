namespace OfficeIMO.Drawing;

/// <summary>
/// Clipped nested drawing element inside an <see cref="OfficeDrawing"/> canvas.
/// Finite negative coordinates are retained for clipped intermediate scenes; drawing insertion APIs still validate the visible clip against their canvas.
/// </summary>
public sealed class OfficeDrawingGroup : OfficeDrawingElement {
    private readonly OfficeDrawing _drawing;

    /// <summary>Creates a clipped nested drawing element.</summary>
    public OfficeDrawingGroup(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath)
        : this(drawing, x, y, clipPath, 0D, 0D, null, null, 0D, 0D) {
    }

    /// <summary>Creates a clipped nested drawing element with an optional destination-space frame transform.</summary>
    public OfficeDrawingGroup(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, OfficeImageFrameTransform? frameTransform)
        : this(drawing, x, y, clipPath, 0D, 0D, frameTransform, null, 0D, 0D) {
    }

    /// <summary>Creates a clipped nested drawing with an independent content offset inside the clip rectangle.</summary>
    public OfficeDrawingGroup(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY)
        : this(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, null, null, 0D, 0D) {
    }

    /// <summary>Creates a clipped nested drawing with independent content offset and optional destination-space frame transform.</summary>
    public OfficeDrawingGroup(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY, OfficeImageFrameTransform? frameTransform)
        : this(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform, null, 0D, 0D) {
    }

    /// <summary>
    /// Creates a clipped nested drawing whose visible paint represents one logical text string.
    /// Raster renderers ignore the metadata, while accessible vector/PDF exporters retain it once.
    /// </summary>
    internal OfficeDrawingGroup(
        OfficeDrawing drawing,
        double x,
        double y,
        OfficeClipPath clipPath,
        double contentOffsetX,
        double contentOffsetY,
        OfficeImageFrameTransform? frameTransform,
        string? actualText,
        double actualTextAnchorX,
        double actualTextAnchorY) {
        if (actualText != null && actualText.Length == 0) {
            throw new ArgumentException("Logical text cannot be empty.", nameof(actualText));
        }
        ArgumentNullException.ThrowIfNull(drawing);

        ArgumentNullException.ThrowIfNull(clipPath);

        ValidateFinite(x, nameof(x));
        ValidateFinite(y, nameof(y));
        ValidateFinite(contentOffsetX, nameof(contentOffsetX));
        ValidateFinite(contentOffsetY, nameof(contentOffsetY));
        ValidateFinite(actualTextAnchorX, nameof(actualTextAnchorX));
        ValidateFinite(actualTextAnchorY, nameof(actualTextAnchorY));
        _drawing = drawing.Clone();
        X = x;
        Y = y;
        ClipPath = clipPath.Clone();
        ContentOffsetX = contentOffsetX;
        ContentOffsetY = contentOffsetY;
        FrameTransform = frameTransform;
        ActualText = actualText;
        ActualTextAnchorX = actualTextAnchorX;
        ActualTextAnchorY = actualTextAnchorY;
    }

    // For a renderer's working drawing, which only reads the content it shares with the source.
    private OfficeDrawingGroup(OfficeDrawingGroup source, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform) {
        _drawing = source._drawing;
        X = offsetX + source.X;
        Y = offsetY + source.Y;
        ClipPath = source.ClipPath;
        ContentOffsetX = source.ContentOffsetX;
        ContentOffsetY = source.ContentOffsetY;
        FrameTransform = frameTransform;
        ActualText = source.ActualText;
        ActualTextAnchorX = offsetX + source.ActualTextAnchorX;
        ActualTextAnchorY = offsetY + source.ActualTextAnchorY;
        UnfilteredGeometryBounds = source.UnfilteredGeometryBounds;
        SharesContent = source.SharesContent;
    }

    private OfficeDrawingGroup(OfficeDrawing content, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY, bool sharesContent) {
        _drawing = content;
        X = x;
        Y = y;
        ClipPath = clipPath;
        ContentOffsetX = contentOffsetX;
        ContentOffsetY = contentOffsetY;
        SharesContent = sharesContent;
    }

    /// <summary>
    /// Places content that many groups draw, without a copy for each of them. The caller gives the content and the clip
    /// away: nothing may change them afterwards. The public <see cref="Drawing"/> still returns a detached copy.
    /// </summary>
    internal static OfficeDrawingGroup CreateShared(OfficeDrawing content, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY) =>
        new OfficeDrawingGroup(content, x, y, clipPath, contentOffsetX, contentOffsetY, sharesContent: true);

    /// <summary>Whether other groups draw the same content, which copies of this group then keep referring to.</summary>
    internal bool SharesContent { get; }

    /// <summary>The same group moved by an offset, for a drawing with <see cref="OfficeDrawing.SharesNestedContent"/>.</summary>
    internal OfficeDrawingGroup ShareAt(double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform) =>
        new OfficeDrawingGroup(this, offsetX, offsetY, frameTransform);

    /// <summary>Detached nested drawing content.</summary>
    public OfficeDrawing Drawing => _drawing.Clone();

    /// <summary>Nested drawing content used by renderers without additional cloning.</summary>
    internal OfficeDrawing InnerDrawing => _drawing;

    /// <summary>Group horizontal position inside the parent drawing.</summary>
    public double X { get; }

    /// <summary>Group vertical position inside the parent drawing.</summary>
    public double Y { get; }

    /// <summary>Clipping path in group-local coordinates.</summary>
    public OfficeClipPath ClipPath { get; }

    /// <summary>Horizontal translation applied to nested content after the clip is positioned.</summary>
    public double ContentOffsetX { get; }

    /// <summary>Vertical translation applied to nested content after the clip is positioned.</summary>
    public double ContentOffsetY { get; }

    /// <summary>Optional destination-space frame transform applied to the group and its clipping path.</summary>
    public OfficeImageFrameTransform? FrameTransform { get; }

    /// <summary>Logical replacement text represented by the group's vector paint, when any.</summary>
    public string? ActualText { get; }

    /// <summary>Horizontal anchor for the logical text in parent drawing coordinates.</summary>
    public double ActualTextAnchorX { get; }

    /// <summary>Vertical anchor for the logical text in parent drawing coordinates.</summary>
    public double ActualTextAnchorY { get; }

    // Bounds of geometry before filter paint, relative to the group origin and
    // before its frame transform. Filter expansion must not change an enclosing
    // SVG object's bounding box. This metadata does not affect paint or clips.
    internal (double Left, double Top, double Right, double Bottom)? UnfilteredGeometryBounds { get; set; }

    internal override OfficeDrawingElement CloneElement() {
        if (SharesContent) return ShareAt(0D, 0D, FrameTransform);
        OfficeDrawingGroup clone = ActualText == null
            ? new OfficeDrawingGroup(_drawing, X, Y, ClipPath, ContentOffsetX, ContentOffsetY, FrameTransform)
            : new OfficeDrawingGroup(_drawing, X, Y, ClipPath, ContentOffsetX, ContentOffsetY, FrameTransform, ActualText, ActualTextAnchorX, ActualTextAnchorY);
        clone.UnfilteredGeometryBounds = UnfilteredGeometryBounds;
        return clone;
    }

    private static void ValidateFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing group content offsets must be finite.");
        }
    }

}
