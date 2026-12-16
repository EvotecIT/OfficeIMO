using System.Globalization;

namespace OfficeIMO;

/// <summary>Distances inward from each edge of a box, such as cell padding or text-frame margins.</summary>
/// <remarks>The default value has no insets.</remarks>
public readonly struct OfficeInsets : IEquatable<OfficeInsets> {
    /// <summary>Creates insets for each edge.</summary>
    /// <param name="left">Inset from the left edge.</param>
    /// <param name="top">Inset from the top edge.</param>
    /// <param name="right">Inset from the right edge.</param>
    /// <param name="bottom">Inset from the bottom edge.</param>
    public OfficeInsets(OfficeLength left, OfficeLength top, OfficeLength right, OfficeLength bottom) {
        Left = left;
        Top = top;
        Right = right;
        Bottom = bottom;
    }

    /// <summary>Gets the inset from the left edge.</summary>
    public OfficeLength Left { get; }

    /// <summary>Gets the inset from the top edge.</summary>
    public OfficeLength Top { get; }

    /// <summary>Gets the inset from the right edge.</summary>
    public OfficeLength Right { get; }

    /// <summary>Gets the inset from the bottom edge.</summary>
    public OfficeLength Bottom { get; }

    /// <summary>Creates the same inset on every edge.</summary>
    /// <param name="length">The inset for all four edges.</param>
    public static OfficeInsets Uniform(OfficeLength length) => new OfficeInsets(length, length, length, length);

    /// <inheritdoc />
    public bool Equals(OfficeInsets other) => Left == other.Left && Top == other.Top && Right == other.Right && Bottom == other.Bottom;

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OfficeInsets other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() {
        unchecked {
            int hash = Left.GetHashCode();
            hash = (hash * 397) ^ Top.GetHashCode();
            hash = (hash * 397) ^ Right.GetHashCode();
            return (hash * 397) ^ Bottom.GetHashCode();
        }
    }

    /// <summary>Returns the insets as left, top, right and bottom.</summary>
    public override string ToString() => string.Format(CultureInfo.InvariantCulture, "{0}, {1}, {2}, {3}", Left, Top, Right, Bottom);

    /// <summary>Compares two sets of insets for equality.</summary>
    public static bool operator ==(OfficeInsets left, OfficeInsets right) => left.Equals(right);

    /// <summary>Compares two sets of insets for inequality.</summary>
    public static bool operator !=(OfficeInsets left, OfficeInsets right) => !left.Equals(right);
}
