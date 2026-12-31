namespace OfficeIMO.Drawing;

/// <summary>
/// Ordered nested drawing content painted through one affine transform and isolated opacity group.
/// </summary>
public sealed class OfficeDrawingEffectGroup : OfficeDrawingElement {
    // SVG markers are paint attached to a shape, not part of its object geometry.
    internal bool IsSvgMarkerPaint { get; set; }
    // Measured text surfaces already retain their full ink. Expanding them to a
    // fitted ancestor's viewport adds empty pixels without retaining more paint.
    internal bool HasCompleteLocalPaintBounds { get; set; }
    private readonly OfficeDrawing _drawing;

    /// <summary>Creates a transformed, isolated nested drawing group.</summary>
    public OfficeDrawingEffectGroup(OfficeDrawing drawing, OfficeTransform transform, double opacity = 1D)
        : this(drawing, transform, OfficeBlendMode.Normal, null, opacity) { }

    /// <summary>Creates a transformed group with managed blending and an optional vector soft mask.</summary>
    public OfficeDrawingEffectGroup(
        OfficeDrawing drawing,
        OfficeTransform transform,
        OfficeBlendMode blendMode,
        OfficeDrawingSoftMask? softMask = null,
        double opacity = 1D) {
        ArgumentNullException.ThrowIfNull(drawing);
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Group opacity must be between zero and one.");
        }
        _drawing = drawing.Clone();
        Transform = transform;
        Opacity = opacity;
        BlendMode = blendMode;
        SoftMask = softMask?.Clone();
    }

    // For a renderer's working drawing, which only reads the content and mask it shares with the source.
    private OfficeDrawingEffectGroup(OfficeDrawingEffectGroup source, OfficeTransform transform) {
        _drawing = source._drawing;
        Transform = transform;
        Opacity = source.Opacity;
        BlendMode = source.BlendMode;
        SoftMask = source.SoftMask;
        UnfilteredGeometryBounds = source.UnfilteredGeometryBounds;
        IsSvgMarkerPaint = source.IsSvgMarkerPaint;
        HasCompleteLocalPaintBounds = source.HasCompleteLocalPaintBounds;
        SourceElementIds = source.SourceElementIds;
        SourcePaintOrder = source.SourcePaintOrder;
        SourceTextKey = source.SourceTextKey;
    }

    /// <summary>The same group at another placement, for a drawing with <see cref="OfficeDrawing.SharesNestedContent"/>.</summary>
    internal OfficeDrawingEffectGroup ShareAt(OfficeTransform transform) => new OfficeDrawingEffectGroup(this, transform);

    /// <summary>Detached nested drawing content.</summary>
    public OfficeDrawing Drawing => _drawing.Clone();

    /// <summary>Nested drawing content used by renderers without another clone.</summary>
    internal OfficeDrawing InnerDrawing => _drawing;

    /// <summary>Destination-space affine transform applied to the whole group.</summary>
    public OfficeTransform Transform { get; }

    /// <summary>Isolated group opacity from zero through one.</summary>
    public double Opacity { get; }

    /// <summary>Blend operation used against the existing destination.</summary>
    public OfficeBlendMode BlendMode { get; }

    /// <summary>Optional detached vector soft mask.</summary>
    public OfficeDrawingSoftMask? SoftMask { get; }

    // Filter geometry before paint expansion, in the group's pre-transform space.
    internal (double Left, double Top, double Right, double Bottom)? UnfilteredGeometryBounds { get; set; }

    internal override OfficeDrawingElement CloneElement() => new OfficeDrawingEffectGroup(_drawing, Transform, BlendMode, SoftMask, Opacity) {
        UnfilteredGeometryBounds = UnfilteredGeometryBounds,
        IsSvgMarkerPaint = IsSvgMarkerPaint,
        HasCompleteLocalPaintBounds = HasCompleteLocalPaintBounds
    };
}
