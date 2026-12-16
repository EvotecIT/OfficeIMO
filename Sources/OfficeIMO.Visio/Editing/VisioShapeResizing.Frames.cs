namespace OfficeIMO.Visio;

internal static partial class VisioShapeResizing {
    private static (double X, double Y) FrameScale(double angle, double x, double y) {
        if (!Finite(angle)) throw new NotSupportedException("Resizing requires finite frame angles.");
        if (Math.Abs(x - y) < 1e-12 || Math.Abs(Math.Sin(angle)) < 1e-12) return (x, y);
        if (Math.Abs(Math.Cos(angle)) < 1e-12) return (y, x);
        throw new NotSupportedException("Unequal scaling of this rotated child or text frame requires a shear. Use uniform resizing.");
    }

    private static void ScaleTextFrame(VisioShape source, VisioShape target, double x, double y) {
        if (target.TextStyle is not VisioTextStyle style) return;
        (double frameX, double frameY) = FrameScale(style.TextAngle ?? 0, x, y);
        style.TextPinXInches *= x; style.TextPinYInches *= y;
        if (frameX == x && frameY == y) {
            style.TextWidthInches *= x; style.TextHeightInches *= y;
        } else {
            // A rotated frame's omitted extents would otherwise default to the
            // resized shape axes rather than its own swapped axes.
            style.TextWidthInches = (style.TextWidthInches ?? source.WidthInches) * frameX;
            style.TextHeightInches = (style.TextHeightInches ?? source.HeightInches) * frameY;
        }
        style.TextLocPinXInches *= frameX; style.TextLocPinYInches *= frameY;
        foreach (double? value in new[] { style.TextPinXInches, style.TextPinYInches, style.TextWidthInches, style.TextHeightInches, style.TextLocPinXInches, style.TextLocPinYInches })
            if (value.HasValue && !Finite(value.Value)) throw new NotSupportedException("Resizing requires finite cached text frames.");
    }
}
