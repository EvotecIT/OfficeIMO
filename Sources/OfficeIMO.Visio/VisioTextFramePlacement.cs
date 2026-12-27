using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Projects a cached shape text frame and its margin inset into page coordinates without editing the model.</summary>
internal readonly struct VisioTextFramePlacement {
    private VisioTextFramePlacement(double x, double y, double width, double height, double angle) {
        PageX = x; PageY = y; ContentWidth = width; ContentHeight = height; Angle = angle;
    }

    internal double PageX { get; }
    internal double PageY { get; }
    internal double ContentWidth { get; }
    internal double ContentHeight { get; }
    internal double Angle { get; }

    /// <summary>Whether the shape has text and doesn't hide it.</summary>
    internal static bool ShowsText(VisioShape shape) => !string.IsNullOrEmpty(shape.Text) &&
        (!VisioShapeGeometry.TryParseLiteralWithoutShape(VisioFillGradient.Cell(shape, "HideText"), out double hidden) || hidden == 0D);

    /// <summary>
    /// Rotates the native local-pin offset and asymmetric margins in text-frame axes,
    /// then applies each containing shape's existing transform. Renderer fitting minimums
    /// are deliberately separate from the cached frame's position.
    /// </summary>
    internal static VisioTextFramePlacement Resolve(VisioShape shape, double drawingToPhysical, VisioNativeShapeTransform? nativeTransform = null) {
        VisioNativeShapeTransform transform = nativeTransform ?? VisioNativeShapeTransform.Create(shape);
        VisioTextStyle? style = shape.TextStyle;
        double width = style?.TextWidthInches ?? shape.WidthInches;
        double height = style?.TextHeightInches ?? shape.HeightInches;
        // Text-block margins are physical inches even on a scaled drawing. Convert them
        // before composing the inset with the cached drawing-unit frame and local pins.
        double left = Margin(style?.LeftMarginInches, "LeftMargin", 0.05D), right = Margin(style?.RightMarginInches, "RightMargin", 0.05D);
        double top = Margin(style?.TopMarginInches, "TopMargin", 0.03D), bottom = Margin(style?.BottomMarginInches, "BottomMargin", 0.03D);
        double angle = style?.TextAngle ?? 0D;
        // Visio's local Y axis points up: a larger top margin moves the content down.
        var offset = new OfficePoint(width / 2D - (style?.TextLocPinXInches ?? width / 2D) + (left - right) / 2D,
            height / 2D - (style?.TextLocPinYInches ?? height / 2D) + (bottom - top) / 2D);
        // MS-VSDX 2.2.8.5.1: subtract the text local pin, reflect in the shape's
        // local axes, rotate by TxtAngle, and finally add TxtPin before going to page.
        OfficePoint rotated = OfficeTransform.Scale(transform.FlipX ? -1 : 1, transform.FlipY ? -1 : 1)
            .Then(OfficeTransform.RotateDegrees(OfficeGeometry.RadiansToDegrees(angle))).TransformPoint(offset);
        double x = (style?.TextPinXInches ?? shape.WidthInches / 2D) + rotated.X;
        double y = (style?.TextPinYInches ?? shape.HeightInches / 2D) + rotated.Y;
        OfficePoint center = transform.PagePoint(x, y);
        width -= left + right; height -= top + bottom;
        // Vertical text runs down the frame, with its first line at the right.
        return VisioFillGradient.Cell(shape, "TextDirection") == "1"
            ? new VisioTextFramePlacement(center.X, center.Y, height, width, transform.TextAngle(angle) - Math.PI / 2D)
            : new VisioTextFramePlacement(center.X, center.Y, width, height, transform.TextAngle(angle));

        // A margin the shape doesn't set comes from its text style.
        double Margin(double? own, string name, double fallback) => (own ?? (shape.ThemeCells != null && shape.ThemeCells.TryGetValue(name, out string? raw) &&
            VisioShapeGeometry.TryParseLiteralWithoutShape(raw, out double inherited) && inherited >= 0D ? inherited : fallback)) / drawingToPhysical;
    }
}
