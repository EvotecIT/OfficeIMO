using System.Collections.ObjectModel;

namespace OfficeIMO.Drawing;

/// <summary>
/// Clipped, transform-aware repetition of a reusable vector drawing tile.
/// </summary>
public sealed class OfficeDrawingTilingPattern : OfficeDrawingElement {
    private OfficeDrawing _tile;
    private bool _sharesTile;

    /// <summary>Creates a bounded vector tiling pattern.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public OfficeDrawingTilingPattern(
        OfficeDrawing tile,
        OfficeImagePlacement area,
        double horizontalStep,
        double verticalStep,
        OfficeTransform? transform = null,
        double originX = 0D,
        double originY = 0D,
        int maxTileCount = 16384,
        double opacity = 1D)
#pragma warning restore RS0026
        : this(tile, area, horizontalStep, verticalStep, true, true, transform, originX, originY, maxTileCount, opacity) {
    }

    /// <summary>Creates a bounded vector tiling pattern with independent axis repetition.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public OfficeDrawingTilingPattern(
        OfficeDrawing tile,
        OfficeImagePlacement area,
        double horizontalStep,
        double verticalStep,
        bool repeatX,
        bool repeatY,
        OfficeTransform? transform = null,
        double originX = 0D,
        double originY = 0D,
        int maxTileCount = 16384,
        double opacity = 1D) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(tile);
        if (tile.Width <= 0D || tile.Height <= 0D) throw new ArgumentException("Pattern tile dimensions must be positive.", nameof(tile));
        if (area.Width <= 0D || area.Height <= 0D) throw new ArgumentOutOfRangeException(nameof(area), "Pattern area dimensions must be positive.");
        HorizontalStep = ValidateStep(horizontalStep, nameof(horizontalStep));
        VerticalStep = ValidateStep(verticalStep, nameof(verticalStep));
        EnsureFinite(originX, nameof(originX));
        EnsureFinite(originY, nameof(originY));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxTileCount);
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) throw new ArgumentOutOfRangeException(nameof(opacity));

        Transform = transform ?? OfficeTransform.Identity;
        if (!Transform.TryInvert(out _)) throw new ArgumentException("Pattern transform must be invertible.", nameof(transform));
        _tile = tile.Clone();
        Area = area;
        OriginX = originX;
        OriginY = originY;
        MaxTileCount = maxTileCount;
        Opacity = opacity;
        RepeatX = repeatX;
        RepeatY = repeatY;
        TileCount = GetTileTransforms(maxTileCount).Count;
        ExpandedPatternCount = 1L + CountExpandedPatterns(_tile);
    }

    /// <summary>Detached vector tile drawing.</summary>
    public OfficeDrawing Tile => _tile.Clone();

    /// <summary>Destination-space clipping area.</summary>
    public OfficeImagePlacement Area { get; }

    /// <summary>Horizontal distance between tile origins in pattern space.</summary>
    public double HorizontalStep { get; }

    /// <summary>Vertical distance between tile origins in pattern space.</summary>
    public double VerticalStep { get; }

    /// <summary>Pattern-space affine transform.</summary>
    public OfficeTransform Transform { get; }

    /// <summary>Pattern-space horizontal grid origin.</summary>
    public double OriginX { get; }

    /// <summary>Pattern-space vertical grid origin.</summary>
    public double OriginY { get; }

    /// <summary>Maximum number of tiles expanded by renderers.</summary>
    public int MaxTileCount { get; }

    /// <summary>Pattern opacity from zero through one.</summary>
    public double Opacity { get; }

    /// <summary>Whether the origin tile repeats horizontally.</summary>
    public bool RepeatX { get; }

    /// <summary>Whether the origin tile repeats vertically.</summary>
    public bool RepeatY { get; }

    /// <summary>Whether a tile covers the ones below it, as in PDF where rows follow a y axis that points up.</summary>
    internal bool PaintsRowsUpward { get; init; }

    /// <summary>The tile for reading. Copies of a pattern share it, so edits go through <see cref="DetachTile"/>.</summary>
    internal OfficeDrawing InnerTile => _tile;

    /// <summary>The tile for editing, which no other copy of this pattern uses.</summary>
    internal OfficeDrawing DetachTile() {
        if (_sharesTile) {
            _tile = _tile.Clone();
            _sharesTile = false;
        }
        return _tile;
    }

    /// <summary>This pattern and those its tile paints at every level, counted each time one is painted.</summary>
    internal long ExpandedPatternCount { get; }

    /// <summary>Counts the patterns a drawing paints, including those inside their tiles.</summary>
    internal static long CountExpandedPatterns(OfficeDrawing drawing) {
        long count = 0L;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            count += element switch {
                OfficeDrawingTilingPattern pattern => pattern.ExpandedPatternCount,
                OfficeDrawingGroup group => CountExpandedPatterns(group.InnerDrawing),
                OfficeDrawingEffectGroup effect => CountExpandedPatterns(effect.InnerDrawing) +
                    (effect.SoftMask == null ? 0L : CountExpandedPatterns(effect.SoftMask.InnerDrawing)),
                _ => 0L
            };
        }
        return count;
    }

    /// <summary>Number of tiles this pattern paints in its area.</summary>
    internal int TileCount { get; }

    /// <summary>Returns the bounded transforms needed to paint this pattern.</summary>
    public IReadOnlyList<OfficeTransform> GetTileTransforms() => GetTileTransforms(MaxTileCount);

    internal IReadOnlyList<OfficeTransform> GetTileTransforms(int maximumTileCount) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumTileCount);
        Transform.TryInvert(out OfficeTransform inverse);
        OfficePoint topLeft = inverse.TransformPoint(new OfficePoint(Area.X, Area.Y));
        OfficePoint topRight = inverse.TransformPoint(new OfficePoint(Area.X + Area.Width, Area.Y));
        OfficePoint bottomRight = inverse.TransformPoint(new OfficePoint(Area.X + Area.Width, Area.Y + Area.Height));
        OfficePoint bottomLeft = inverse.TransformPoint(new OfficePoint(Area.X, Area.Y + Area.Height));
        double minX = Math.Min(Math.Min(topLeft.X, topRight.X), Math.Min(bottomRight.X, bottomLeft.X));
        double maxX = Math.Max(Math.Max(topLeft.X, topRight.X), Math.Max(bottomRight.X, bottomLeft.X));
        double minY = Math.Min(Math.Min(topLeft.Y, topRight.Y), Math.Min(bottomRight.Y, bottomLeft.Y));
        double maxY = Math.Max(Math.Max(topLeft.Y, topRight.Y), Math.Max(bottomRight.Y, bottomLeft.Y));
        long firstColumn = RepeatX
            ? (long)Math.Floor((minX - OriginX - _tile.Width) / HorizontalStep) + 1L
            : 0L;
        long lastColumn = RepeatX
            ? (long)Math.Ceiling((maxX - OriginX) / HorizontalStep) - 1L
            : OriginX < maxX && OriginX + _tile.Width > minX ? 0L : -1L;
        long firstRow = RepeatY
            ? (long)Math.Floor((minY - OriginY - _tile.Height) / VerticalStep) + 1L
            : 0L;
        long lastRow = RepeatY
            ? (long)Math.Ceiling((maxY - OriginY) / VerticalStep) - 1L
            : OriginY < maxY && OriginY + _tile.Height > minY ? 0L : -1L;
        long columns = Math.Max(0L, lastColumn - firstColumn + 1L);
        long rows = Math.Max(0L, lastRow - firstRow + 1L);
        long count = columns == 0L || rows == 0L || columns > long.MaxValue / rows ? (columns == 0L || rows == 0L ? 0L : long.MaxValue) : columns * rows;
        if (count > maximumTileCount) throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "maxTileCount", maximumTileCount, message: "Vector pattern exceeds the configured tile-count limit.");

        var result = new List<OfficeTransform>((int)count);
        for (long index = 0L; index < rows; index++) {
            long row = PaintsRowsUpward ? lastRow - index : firstRow + index;
            for (long column = firstColumn; column <= lastColumn; column++) {
                result.Add(OfficeTransform.Translate(
                    OriginX + (column * HorizontalStep),
                    OriginY + (row * VerticalStep)).Then(Transform));
            }
        }
        return new ReadOnlyCollection<OfficeTransform>(result);
    }

    internal override OfficeDrawingElement CloneElement() {
        // Patterns inside a tile are copied again at every level around them, so copies keep the same tile until one is edited.
        _sharesTile = true;
        var clone = (OfficeDrawingTilingPattern)MemberwiseClone();
        clone.SourceElementIds = null;
        return clone;
    }

    private static double ValidateStep(double value, string parameterName) {
        EnsureFinite(value, parameterName);
        if (value == 0D) throw new ArgumentOutOfRangeException(parameterName, "Pattern steps must be non-zero.");
        return Math.Abs(value);
    }

    private static void EnsureFinite(double value, string parameterName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(parameterName);
    }
}
