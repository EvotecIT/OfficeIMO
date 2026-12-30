using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Cells of a table and items of a list repeat a few box sizes, so boxes with square corners share one shape for
    // each size and paint. The limit keeps a document without repeats from collecting shapes.
    private const int MaximumSharedBoxShapes = 1024;
    private readonly Dictionary<BoxShapeKey, OfficeShape> _boxShapes = new();

    // Corners with a corner shape are stroked along another line, also when the shape is square and the radii are zero.
    private static bool SharesBoxShape(HtmlResolvedBorderRadii radii) => radii.IsZero && !radii.HasCornerShapes;

    private void KeepBoxShape(BoxShapeKey key, OfficeShape shape) {
        if (_boxShapes.Count >= MaximumSharedBoxShapes) _boxShapes.Clear();
        _boxShapes[key] = shape;
    }

    private enum BoxShapeKind { Fill, Border, Side, BoxSide }

    /// <summary>Everything that decides the shape of a box with square corners, apart from its position.</summary>
    private readonly record struct BoxShapeKey(BoxShapeKind Kind, double Width, double Height, OfficeColor Color, double StrokeWidth = 0D,
        string? Style = null, double Inset = 0D, HtmlBorderEdge Edge = default,
        double Left = 0D, double Top = 0D, double Right = 0D, double Bottom = 0D);
}
