using System.Globalization;

namespace OfficeIMO;

/// <summary>A rectangle in physical lengths: its left and top edges, width and height.</summary>
/// <remarks>Width and height cannot be negative. The default value is an empty rectangle at the origin.</remarks>
public readonly struct OfficeRect : IEquatable<OfficeRect> {
    /// <summary>Creates a rectangle from its left and top edges, width and height.</summary>
    /// <param name="left">Distance of the left edge from the origin.</param>
    /// <param name="top">Distance of the top edge from the origin.</param>
    /// <param name="width">Width; cannot be negative.</param>
    /// <param name="height">Height; cannot be negative.</param>
    public OfficeRect(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height) {
        if (width < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width), "Width cannot be negative.");
        if (height < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height), "Height cannot be negative.");
        Left = left;
        Top = top;
        Width = width;
        Height = height;
    }

    /// <summary>Gets the left edge.</summary>
    public OfficeLength Left { get; }

    /// <summary>Gets the top edge.</summary>
    public OfficeLength Top { get; }

    /// <summary>Gets the width.</summary>
    public OfficeLength Width { get; }

    /// <summary>Gets the height.</summary>
    public OfficeLength Height { get; }

    /// <summary>Gets the right edge, <see cref="Left"/> plus <see cref="Width"/>.</summary>
    public OfficeLength Right => Left + Width;

    /// <summary>Gets the bottom edge, <see cref="Top"/> plus <see cref="Height"/>.</summary>
    public OfficeLength Bottom => Top + Height;

    /// <inheritdoc />
    public bool Equals(OfficeRect other) => Left == other.Left && Top == other.Top && Width == other.Width && Height == other.Height;

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OfficeRect other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() {
        unchecked {
            int hash = Left.GetHashCode();
            hash = (hash * 397) ^ Top.GetHashCode();
            hash = (hash * 397) ^ Width.GetHashCode();
            return (hash * 397) ^ Height.GetHashCode();
        }
    }

    /// <summary>Returns the rectangle as left, top, width and height.</summary>
    public override string ToString() => string.Format(CultureInfo.InvariantCulture, "{0}, {1}, {2}, {3}", Left, Top, Width, Height);

    /// <summary>Compares two rectangles for equality.</summary>
    public static bool operator ==(OfficeRect left, OfficeRect right) => left.Equals(right);

    /// <summary>Compares two rectangles for inequality.</summary>
    public static bool operator !=(OfficeRect left, OfficeRect right) => !left.Equals(right);
}
