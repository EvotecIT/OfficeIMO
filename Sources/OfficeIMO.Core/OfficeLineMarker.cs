namespace OfficeIMO.Drawing;

/// <summary>
/// Describes a reusable marker drawn at the start or end of an open line.
/// </summary>
/// <remarks>
/// This is a renderer primitive. Its numbers are unit-free values in the drawing's local path space, which the owning
/// <see cref="OfficeDrawing"/> maps to output; document models use <see cref="OfficeLength"/> instead.
/// </remarks>
public sealed class OfficeLineMarker {
    /// <summary>Creates a line marker.</summary>
    public OfficeLineMarker(OfficeLineMarkerKind kind, double width, double length) {
        if (kind == OfficeLineMarkerKind.None) {
            throw new ArgumentOutOfRangeException(nameof(kind), "Use null instead of a None line marker.");
        }

        ValidatePositiveFinite(width, nameof(width));
        ValidatePositiveFinite(length, nameof(length));

        Kind = kind;
        Width = width;
        Length = length;
    }

    /// <summary>Marker shape.</summary>
    public OfficeLineMarkerKind Kind { get; }

    /// <summary>Marker width in the caller's layout unit.</summary>
    public double Width { get; }

    /// <summary>Marker length in the caller's layout unit.</summary>
    public double Length { get; }

    /// <summary>How far the tip lies beyond the end point of the line. Zero puts the tip on the end point.</summary>
    internal double TipOffset { get; set; }

    /// <summary>How far before its end point the line itself stops, so that it does not show beside the marker's tip.</summary>
    internal double LineInset { get; set; }

    /// <summary>The distance from the tip to the notch of a stealth marker, or null for the default share of its length.</summary>
    internal double? NotchLength { get; set; }

    /// <summary>Whether the open arrow ends its two strokes with round caps instead of the line's own.</summary>
    internal bool RoundCaps { get; set; }

    /// <summary>Creates a detached copy of this marker.</summary>
    public OfficeLineMarker Clone() => new OfficeLineMarker(Kind, Width, Length) {
        TipOffset = TipOffset, LineInset = LineInset, NotchLength = NotchLength, RoundCaps = RoundCaps
    };

    private static void ValidatePositiveFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Line marker dimensions must be finite positive numbers.");
        }
    }

    /// <summary>
    /// A line end in the proportions of Word and PowerPoint, for sizes from 0 (small) to 2 (large). A solid head is 2, 3 or 5
    /// line widths wide and long, of a line that is at least two points wide. Its tip lies on the end of the line, which stops
    /// inside the head; a diamond or an oval is centered on the end. The open head is stroked with the line's own width, and the
    /// outer point of its miter lies on the end of the line.
    /// </summary>
    internal static OfficeLineMarker? CreateOfficeLineEnd(OfficeLineMarkerKind kind, int widthSize, int lengthSize, double lineWidth) {
        const double minimumBasis = 2D;
        if (kind == OfficeLineMarkerKind.None || lineWidth <= 0D) return null;
        double basis = Math.Max(lineWidth, minimumBasis);
        if (kind == OfficeLineMarkerKind.Arrow) {
            double openWidth = basis * (widthSize == 0 ? 2.5D : widthSize == 1 ? 3.5D : 5D);
            double openLength = basis * (lengthSize == 0 ? 2D : lengthSize == 1 ? 3D : 4.5D);
            double miter = lineWidth / 2D * Math.Sqrt(openLength * openLength + openWidth * openWidth / 4D) / (openWidth / 2D);
            return new OfficeLineMarker(kind, openWidth, openLength) { TipOffset = -miter, LineInset = miter, RoundCaps = true };
        }
        double width = basis * GetFactor(widthSize), length = basis * GetFactor(lengthSize);
        return kind switch {
            OfficeLineMarkerKind.Triangle => new OfficeLineMarker(kind, width, length) { LineInset = length - basis / 2D },
            OfficeLineMarkerKind.Stealth => new OfficeLineMarker(kind, width, length) {
                NotchLength = basis * (lengthSize + 1), LineInset = basis * (lengthSize + 1)
            },
            _ => new OfficeLineMarker(kind, width, length) { TipOffset = length / 2D }
        };

        static double GetFactor(int size) => size == 0 ? 2D : size == 1 ? 3D : 5D;
    }
}
