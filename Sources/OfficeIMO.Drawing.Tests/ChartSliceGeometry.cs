using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

/// <summary>Reads pie and doughnut slices, which the chart renderer draws as paths with cubic Bézier arcs.</summary>
internal static class ChartSliceGeometry {
    internal static bool IsSlice(OfficeDrawingShape shape) => shape.Shape.Kind == OfficeShapeKind.Path &&
        shape.Shape.PathCommands.Any(command => command.Kind == OfficePathCommandKind.CubicBezierTo);

    internal static OfficeDrawingShape[] Slices(OfficeDrawing drawing) => drawing.Shapes.Where(IsSlice).ToArray();

    /// <summary>
    /// Local points that lie on the slice outline: the path's move, line and curve end points. Arcs break at the
    /// circle's axis extremes, so these include the outline's extreme points. A polygon returns its points.
    /// </summary>
    internal static IReadOnlyList<OfficePoint> Vertices(OfficeShape shape) => shape.Kind == OfficeShapeKind.Path
        ? shape.PathCommands.Where(command => command.Kind != OfficePathCommandKind.Close).Select(command => command.Point).ToArray()
        : shape.Points;
}
