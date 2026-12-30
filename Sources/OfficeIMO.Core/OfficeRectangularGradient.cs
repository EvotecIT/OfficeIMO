namespace OfficeIMO.Drawing;

/// <summary>A gradient that runs from an inner rectangle to the edges, which no vector gradient describes.</summary>
internal static class OfficeRectangularGradient {
    /// <summary>Creates the gradient as a PNG image to stretch over a shape. The inner rectangle is given by its distance from the edges, as parts of the size.</summary>
    internal static byte[] CreateImage(IReadOnlyList<OfficeGradientStop> stops, double left, double top, double right, double bottom,
        int columns = 256, int rows = 256) {
        var image = new OfficeRasterImage(columns, rows);
        for (int y = 0; y < rows; y++) {
            double down = Distance((y + 0.5D) / rows, top, bottom);
            for (int x = 0; x < columns; x++) image.SetPixel(x, y, ColorAt(stops, Math.Max(down, Distance((x + 0.5D) / columns, left, right))));
        }
        return OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Png);

        static double Distance(double position, double before, double after) =>
            position < before ? (before - position) / before : position > 1D - after ? (position - 1D + after) / after : 0D;
    }

    /// <summary>The color of a gradient at a position from 0 to 1.</summary>
    internal static OfficeColor ColorAt(IReadOnlyList<OfficeGradientStop> stops, double position) {
        for (int i = 1; i < stops.Count; i++) {
            if (position > stops[i].Offset && i < stops.Count - 1) continue;
            double span = stops[i].Offset - stops[i - 1].Offset;
            double share = span <= 0D ? 1D : Math.Max(0D, Math.Min(1D, (position - stops[i - 1].Offset) / span));
            OfficeColor from = stops[i - 1].Color, to = stops[i].Color;
            byte Mix(byte a, byte b) => (byte)Math.Round(a + (b - a) * share);
            return OfficeColor.FromRgba(Mix(from.R, to.R), Mix(from.G, to.G), Mix(from.B, to.B), Mix(from.A, to.A));
        }
        return stops[stops.Count - 1].Color;
    }
}
