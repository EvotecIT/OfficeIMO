using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>A transformed box, which resolves its transform again for the part of the box that a page shows.</summary>
/// <param name="Resolve">Gets the transform and 3D plane of the box at a position and height.</param>
/// <param name="X">Left border edge.</param>
/// <param name="Y">Top border edge.</param>
/// <param name="Height">Border box height.</param>
internal sealed record HtmlRenderTransformedBox(
    Func<double, double, double, (OfficeTransform Transform, HtmlRenderGroup3D? Plane)> Resolve, double X, double Y, double Height) {
    internal HtmlRenderTransformedBox Translate(double x, double y) => x == 0D && y == 0D ? this : this with { X = X + x, Y = Y + y };

    /// <summary>The part of the box between two positions. Content below the box is a part of its own.</summary>
    internal HtmlRenderTransformedBox Slice(double top, double bottom) {
        double boxTop = Math.Max(top, Y);
        double boxBottom = Y + Height > boxTop + 0.0001D ? Math.Min(bottom, Y + Height) : bottom;
        return this with { Y = boxTop, Height = Math.Max(0.01D, boxBottom - boxTop) };
    }
}
