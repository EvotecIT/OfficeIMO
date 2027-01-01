using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeConditionalIconRenderer {
    private const double PixelsPerPoint = 4D / 3D;

    /// <summary>
    /// Gets the square of an icon in a cell, in the unit of the cell, which is a CSS pixel. Excel makes it one point larger than the
    /// font of the cell and moves it further from the edge as the font grows, as measured in its PDF files at 11 and 36 points.
    /// It stands where the text of the cell stands vertically, and never leaves the cell.
    /// </summary>
    public static (double X, double Y, double Size) GetCellBounds(double width, double height, double scale = 1D,
        double fontSizePoints = 11D, OfficeTextVerticalAlignment alignment = OfficeTextVerticalAlignment.Bottom) {
        if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0D) throw new ArgumentOutOfRangeException(nameof(width));
        if (double.IsNaN(height) || double.IsInfinity(height) || height <= 0D) throw new ArgumentOutOfRangeException(nameof(height));
        if (double.IsNaN(scale) || double.IsInfinity(scale) || scale <= 0D) throw new ArgumentOutOfRangeException(nameof(scale));
        double x = Math.Min(Math.Max(0D, fontSizePoints / 8D - 0.42D) * PixelsPerPoint, width);
        double size = Math.Max(0D, Math.Min((fontSizePoints + 1D) * PixelsPerPoint, Math.Min(height, width - x)));
        double gap = Math.Min((0.39D + fontSizePoints * 0.0192D) * PixelsPerPoint, (height - size) / 2D);
        double y = alignment switch {
            OfficeTextVerticalAlignment.Top => gap,
            OfficeTextVerticalAlignment.Bottom => height - size - gap,
            _ => (height - size) / 2D
        };
        return (x * scale, y * scale, size * scale);
    }

    /// <summary>Creates a vector drawing using the same artwork as SVG and raster conditional icons.</summary>
    public static OfficeDrawing CreateDrawing(OfficeConditionalIcon icon) {
        if (icon.Kind == OfficeConditionalIconKind.None) return new OfficeDrawing(Grid, Grid);
        var svg = new StringBuilder("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"24\" height=\"24\" viewBox=\"0 0 24 24\">");
        AppendSvg(svg, 0D, 0D, Grid, icon);
        svg.Append("</svg>");
        if (!OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), out OfficeDrawing? drawing) || drawing == null) {
            throw new InvalidOperationException("Conditional icon artwork could not be read as a vector drawing.");
        }
        return drawing;
    }
}
