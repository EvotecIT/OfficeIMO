using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Positioned vector shape produced by HTML paint preparation.
/// </summary>
public sealed class HtmlRenderShape : HtmlRenderVisual {
    private OfficeShape _shape;
    // Boxed: the four sides are larger than the rest of the visual, and few of its many copies have them.
    private readonly object? _fragmentSideBorders;

    internal HtmlRenderShape(OfficeShape shape, double x, double y, int paintOrder, string? linkUri = null, string? source = null, double? layoutY = null, double? layoutHeight = null, bool isAtomicReplacedPlaceholder = false, bool canExtendFragmentBackground = false, bool isCollapsedTableBorder = false, double? collapsedBorderBoundaryY = null, HtmlRenderBorderEdges? fragmentSideBorders = null, bool canExtendFragmentColumnRule = false)
        : base(HtmlRenderVisualKind.Shape, x, y, shape?.Width ?? 0D, shape?.Height ?? 0D, paintOrder, linkUri, source, layoutY, layoutHeight) {
        _shape = shape?.Clone() ?? throw new ArgumentNullException(nameof(shape));
        IsAtomicReplacedPlaceholder = isAtomicReplacedPlaceholder;
        CanExtendFragmentBackground = canExtendFragmentBackground;
        _fragmentSideBorders = fragmentSideBorders;
        IsCollapsedTableBorder = isCollapsedTableBorder;
        CollapsedBorderBoundaryY = collapsedBorderBoundaryY;
        CanExtendFragmentColumnRule = canExtendFragmentColumnRule;
    }

    /// <summary>Creates a visual that keeps <paramref name="shape"/> itself. The caller no longer changes the shape, so equal boxes can share it.</summary>
    internal static HtmlRenderShape CreateShared(OfficeShape shape, double x, double y, int paintOrder, string? source,
        bool canExtendFragmentBackground = false, HtmlRenderBorderEdges? fragmentSideBorders = null) =>
        new(shape, x, y, paintOrder, source, canExtendFragmentBackground, fragmentSideBorders);

    private HtmlRenderShape(OfficeShape shape, double x, double y, int paintOrder, string? source,
        bool canExtendFragmentBackground, HtmlRenderBorderEdges? fragmentSideBorders)
        : base(HtmlRenderVisualKind.Shape, x, y, shape.Width, shape.Height, paintOrder, null, source) {
        _shape = shape;
        CanExtendFragmentBackground = canExtendFragmentBackground;
        _fragmentSideBorders = fragmentSideBorders;
    }

    /// <summary>Creates and retains a private line for one resolved collapsed-border stroke.</summary>
    internal static HtmlRenderShape CreateCollapsedBorderStroke(
        bool horizontal, double x, double y, double length, OfficeColor color, double width,
        OfficeStrokeDashStyle dashStyle, int paintOrder,
        string source, double? horizontalBoundaryY = null, CollapsedBorderStrokeShapes? shapes = null, double before = 0D, double after = 0D) {
        OfficeShape shape = shapes?.Get(horizontal, length + before + after, color, width, dashStyle)
            ?? CreateCollapsedBorderLine(horizontal, length + before + after, color, width, dashStyle);
        return CreateCollapsedBorderStroke(horizontal, x, y, shape, paintOrder, source, horizontalBoundaryY, before, after);
    }

    /// <summary>
    /// Creates one resolved collapsed-border stroke from a line that no caller changes. A vertical line can be painted
    /// beyond its rows, or stop before their ends, to meet the lines that cross it; its layout still covers the rows.
    /// </summary>
    internal static HtmlRenderShape CreateCollapsedBorderStroke(bool horizontal, double x, double y, OfficeShape shape,
        int paintOrder, string source, double? horizontalBoundaryY, double before = 0D, double after = 0D) {
        // Retain the horizontal stroke's extent when pagination slices between rows.
        double layoutHeight = horizontal ? Math.Max(0.01D, shape.StrokeWidth) : shape.Height - before - after;
        double layoutY = horizontal ? y - layoutHeight / 2D : y;
        return new HtmlRenderShape(shape, horizontal ? x - before : x, horizontal ? y : y - before, paintOrder, source, layoutY, layoutHeight,
            horizontal ? horizontalBoundaryY ?? y : null);
    }

    private static OfficeShape CreateCollapsedBorderLine(bool horizontal, double length, OfficeColor color, double width,
        OfficeStrokeDashStyle dashStyle) {
        OfficeShape shape = horizontal
            ? OfficeShape.Line(0D, 0D, length, 0D)
            : OfficeShape.Line(0D, 0D, 0D, length);
        // Retain a positive layout frame without tilting the stroke across pixel boundaries.
        if (horizontal) shape.Height = 0.0001D;
        else shape.Width = 0.0001D;
        shape.StrokeColor = color;
        shape.StrokeWidth = width;
        HtmlRenderBorderStrokes.ApplyDashes(shape, dashStyle, length);
        shape.FillColor = null;
        return shape;
    }

    /// <summary>
    /// One table's distinct collapsed-border lines. Most grid segments repeat a column width or row height,
    /// so equal strokes share one immutable line, as position-only copies already do.
    /// </summary>
    internal sealed class CollapsedBorderStrokeShapes(int maximumCount = int.MaxValue) {
        private readonly Dictionary<(bool Horizontal, double Length, OfficeColor Color, double Width, OfficeStrokeDashStyle Dash), OfficeShape> _shapes = new();

        internal OfficeShape Get(bool horizontal, double length, OfficeColor color, double width,
            OfficeStrokeDashStyle dashStyle) {
            var key = (horizontal, length, color, width, dashStyle);
            if (!_shapes.TryGetValue(key, out OfficeShape? shape)) {
                shape = CreateCollapsedBorderLine(horizontal, length, color, width, dashStyle);
                if (_shapes.Count >= maximumCount) _shapes.Clear();
                _shapes.Add(key, shape);
            }
            return shape;
        }
    }

    // Only the collapsed-border factory supplies this private line; equal strokes of one table may share it.
    private HtmlRenderShape(OfficeShape collapsedBorder, double x, double y, int paintOrder,
        string source, double layoutY, double layoutHeight, double? collapsedBorderBoundaryY)
        : base(HtmlRenderVisualKind.Shape, x, y, collapsedBorder.Width, collapsedBorder.Height,
            paintOrder, null, source, layoutY, layoutHeight) {
        _shape = collapsedBorder;
        IsCollapsedTableBorder = true;
        CollapsedBorderBoundaryY = collapsedBorderBoundaryY;
    }

    // A visual's private geometry is immutable: public Shape reads return detached
    // copies, and internal readers clone before editing. Position-only projections
    // can therefore share this snapshot without another shape/effect graph copy.
    private HtmlRenderShape(HtmlRenderShape source, double x, double y, int paintOrder,
        double layoutY, double? collapsedBorderBoundaryY)
        : base(HtmlRenderVisualKind.Shape, x, y, source.Width, source.Height, paintOrder,
            source.LinkUri, source.Source, layoutY, source.LayoutHeight) {
        _shape = source._shape;
        IsAtomicReplacedPlaceholder = source.IsAtomicReplacedPlaceholder;
        CanExtendFragmentBackground = source.CanExtendFragmentBackground;
        _fragmentSideBorders = source._fragmentSideBorders;
        IsCollapsedTableBorder = source.IsCollapsedTableBorder;
        CollapsedBorderBoundaryY = collapsedBorderBoundaryY;
        CanExtendFragmentColumnRule = source.CanExtendFragmentColumnRule;
    }

    internal bool IsAtomicReplacedPlaceholder { get; }

    /// <summary>Plain auto-height box paint that may cover unused space in a continuing page fragment.</summary>
    internal bool CanExtendFragmentBackground { get; }

    /// <summary>Rule paint before a deferred spanner may cover the current page's unused body space.</summary>
    internal bool CanExtendFragmentColumnRule { get; }

    /// <summary>Own solid box sides accompanying an eligible slice background through fragment slack.</summary>
    internal HtmlRenderBorderEdges? FragmentSideBorders => (HtmlRenderBorderEdges?)_fragmentSideBorders;

    /// <summary>Grid paint that follows cell backgrounds and retains full strokes at row-boundary cuts.</summary>
    internal bool IsCollapsedTableBorder { get; }

    /// <summary>Logical horizontal grid edge shared by all strokes of a collapsed rule.</summary>
    internal double? CollapsedBorderBoundaryY { get; }

    /// <summary>Independent snapshot of the shared dependency-free vector shape.</summary>
    public OfficeShape Shape => _shape.Clone();

    /// <summary>Owned immutable geometry for internal readers; clone it before editing.</summary>
    internal OfficeShape InnerShape => _shape;

    internal HtmlRenderShape MapColors(Func<OfficeColor, OfficeColor> map) {
        var mapped = new HtmlRenderShape(this, X, Y, PaintOrder, LayoutY, CollapsedBorderBoundaryY) { _shape = _shape.Clone() };
        mapped._shape.MapColors(map);
        return CopyStackingContextTo(mapped);
    }

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderShape(this, X + offsetX, Y + offsetY, paintOrder, LayoutY + offsetY, CollapsedBorderBoundaryY + offsetY);

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderShape(this, X + offsetX, Y + offsetY, paintOrder, LayoutY, CollapsedBorderBoundaryY);

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        double? boundaryY = CollapsedBorderBoundaryY;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (offset.PaintOnly) continue;
            layoutY += offset.Y;
            boundaryY += offset.Y;
        }
        return CopyStackingContextTo(new HtmlRenderShape(this, x, y, paintOrder, layoutY, boundaryY));
    }

    internal override bool TryPack(HtmlRenderPackedVisuals.Writer writer) {
        PackCommon(writer);
        writer.Structure((IsAtomicReplacedPlaceholder ? 1 : 0) | (CanExtendFragmentBackground ? 2 : 0) | (CanExtendFragmentColumnRule ? 4 : 0)
            | (IsCollapsedTableBorder ? 8 : 0) | NullableFlag(CollapsedBorderBoundaryY, 16));
        if (CollapsedBorderBoundaryY is double boundary) writer.Number(boundary);
        writer.Object(_shape);
        writer.Object(_fragmentSideBorders);
        return true;
    }

    internal HtmlRenderShape(HtmlRenderPackedVisuals.Reader reader) : base(HtmlRenderVisualKind.Shape, reader) {
        int state = reader.Structure();
        IsAtomicReplacedPlaceholder = (state & 1) != 0;
        CanExtendFragmentBackground = (state & 2) != 0;
        CanExtendFragmentColumnRule = (state & 4) != 0;
        IsCollapsedTableBorder = (state & 8) != 0;
        if ((state & 16) != 0) CollapsedBorderBoundaryY = reader.Number();
        _shape = (OfficeShape)reader.Object()!;
        _fragmentSideBorders = reader.Object();
    }
}
