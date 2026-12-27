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
}
