using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>How one border style is drawn: its dashes, the two lines of a double border and the tones of a three-dimensional one.</summary>
internal static class HtmlRenderBorderStrokes {
    // Steps between the color of a three-dimensional border and its light and dark tones, on the strongest channel.
    private const double ToneStep = 84.15D;

    /// <summary>
    /// Fits the dashes of a side to its length, so that it starts and ends with a whole dash or dot and corners look alike.
    /// Lines without ends, such as rounded borders, have an infinite length.
    /// </summary>
    internal static void ApplyDashes(OfficeShape shape, OfficeStrokeDashStyle style, double length) {
        shape.StrokeDashStyle = style;
        double width = shape.StrokeWidth;
        if (width <= 0D || style is not (OfficeStrokeDashStyle.Dash or OfficeStrokeDashStyle.Dot)) return;
        bool dotted = style == OfficeStrokeDashStyle.Dot;
        // CSS dots are as long as the border is wide. Browsers draw thin ones square and wider ones round.
        bool round = dotted && width > 3D;
        double dash = dotted ? width : width < 3D ? width * 3D : width * 2D;
        double gap = dotted ? width : width < 3D ? width * 2D : width;
        if (length < dash * 2D + gap) {
            // Two dashes keep their proportion on a side that is too short for them.
            double scale = length / (dash * 2D + gap);
            if (scale <= 0D) return;
            dash *= scale;
            gap *= scale;
            round = false;
        } else if (!double.IsPositiveInfinity(length)) {
            double steps = Math.Floor((length - dash) / (dash + gap));
            double wide = (length - dash * (steps + 1D)) / steps, narrow = (length - dash * (steps + 2D)) / (steps + 1D);
            gap = narrow > 0D && gap - narrow <= wide - gap ? narrow : wide;
        }
        if (round) {
            // Round caps turn a short dash into a dot. A dash much shorter than a pixel would not survive rasterizing.
            // The pattern starts half a dot in, where the center of the first dot is.
            double spacing = dash + gap, dot = width * 0.1D;
            shape.SetStrokeDashArray(new[] { dot, spacing - dot }, spacing - (width - dot) / 2D);
            shape.StrokeLineCap = OfficeStrokeLineCap.Round;
        } else {
            shape.SetStrokeDashArray(new[] { dash, gap });
            shape.StrokeLineCap = OfficeStrokeLineCap.Butt;
        }
    }

    /// <summary>The width of each of the two lines of a double border, in whole pixels where the border has room for them.</summary>
    internal static double DoubleLineWidth(double width) =>
        width >= 3D ? Math.Floor(width / 3D + 0.5D) : Math.Max(0.01D, width / 3D);

    /// <summary>A groove or ridge that is too thin for its two tones is a plain line of its own color.</summary>
    internal static HtmlRenderBorderSide Drawn(HtmlRenderBorderSide side) =>
        side.Style is "groove" or "ridge" && side.Width < 2D ? side.WithStyle("solid") : side;

    /// <summary>The width of the tone at the top or left of a groove or ridge, which gets the odd pixel.</summary>
    internal static double LeadingToneWidth(double width) => Math.Ceiling(width / 2D);

    internal static bool IsThreeDimensional(string style) => style is "groove" or "ridge" or "inset" or "outset";

    /// <summary>The dark or light tone of a three-dimensional border.</summary>
    internal static OfficeColor Tone(OfficeColor color, bool dark) {
        double luminance = OfficeColorContrast.RelativeLuminance(color);
        double strongest = Math.Max(color.R, Math.Max(color.G, color.B));
        // Nearly black lines have no darker tone and nearly white ones no lighter tone that would show.
        if (luminance < 0.014D) return Scale(strongest + ToneStep * (dark ? 1D : 2D));
        if (!dark && luminance > 0.835D) return color;
        return Scale(strongest + (dark ? -ToneStep : ToneStep));

        OfficeColor Scale(double target) {
            target = Math.Max(0D, Math.Min(255D, target));
            if (strongest <= 0D) return OfficeColor.FromRgba((byte)target, (byte)target, (byte)target, color.A);
            double factor = target / strongest;
            return OfficeColor.FromRgba(Channel(color.R), Channel(color.G), Channel(color.B), color.A);

            byte Channel(byte value) => (byte)Math.Min(255D, Math.Round(value * factor));
        }
    }
}
