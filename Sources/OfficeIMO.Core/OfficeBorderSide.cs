using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Describes one visible edge of a rectangular border box.
/// </summary>
public readonly struct OfficeBorderSide : IEquatable<OfficeBorderSide> {
    /// <summary>
    /// Creates a border side.
    /// </summary>
    /// <param name="color">Border color.</param>
    /// <param name="width">Non-negative stroke width. Drawings read it in points, which are their units.</param>
    /// <param name="dashStyle">Border dash style.</param>
    /// <param name="lineKind">Border line composition.</param>
    /// <param name="doubleLineSeparation">Non-negative distance between the two stroke centers of a double line; zero uses three times the width.</param>
    public OfficeBorderSide(OfficeColor color, OfficeLength width, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid, OfficeBorderLineKind lineKind = OfficeBorderLineKind.Single, OfficeLength doubleLineSeparation = default) {
        if (width < OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(nameof(width), "Border width must not be negative.");
        }

        if (doubleLineSeparation < OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(nameof(doubleLineSeparation), "Double-line separation must not be negative.");
        }

        Color = color;
        Width = width;
        DashStyle = dashStyle;
        LineKind = lineKind;
        DoubleLineSeparation = doubleLineSeparation;
    }

    /// <summary>Border color.</summary>
    public OfficeColor Color { get; }

    /// <summary>Border stroke width.</summary>
    public OfficeLength Width { get; }

    /// <summary>Border dash style.</summary>
    public OfficeStrokeDashStyle DashStyle { get; }

    /// <summary>Border line composition.</summary>
    public OfficeBorderLineKind LineKind { get; }

    /// <summary>Distance between the two stroke centers when <see cref="LineKind"/> is <see cref="OfficeBorderLineKind.Double"/>.</summary>
    public OfficeLength DoubleLineSeparation { get; }

    /// <summary>Whether this side should be drawn.</summary>
    public bool IsVisible => Width > OfficeLength.Zero && Color.A > 0;

    /// <inheritdoc />
    public bool Equals(OfficeBorderSide other) =>
        Color == other.Color &&
        Width.Equals(other.Width) &&
        DashStyle == other.DashStyle &&
        LineKind == other.LineKind &&
        DoubleLineSeparation.Equals(other.DoubleLineSeparation);

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OfficeBorderSide other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() {
        unchecked {
            int hash = 17;
            hash = (hash * 31) + Color.GetHashCode();
            hash = (hash * 31) + Width.GetHashCode();
            hash = (hash * 31) + DashStyle.GetHashCode();
            hash = (hash * 31) + LineKind.GetHashCode();
            hash = (hash * 31) + DoubleLineSeparation.GetHashCode();
            return hash;
        }
    }

    /// <summary>Compares two border sides for equality.</summary>
    public static bool operator ==(OfficeBorderSide left, OfficeBorderSide right) => left.Equals(right);

    /// <summary>Compares two border sides for inequality.</summary>
    public static bool operator !=(OfficeBorderSide left, OfficeBorderSide right) => !left.Equals(right);
}
