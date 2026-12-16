namespace OfficeIMO;

/// <summary>How a line spacing value is interpreted.</summary>
public enum OfficeLineSpacingRule {
    /// <summary>A multiple of the normal line height; 1 is single spacing.</summary>
    Multiple,
    /// <summary>A fixed line height.</summary>
    Exact,
    /// <summary>A minimum line height; taller content makes the line taller.</summary>
    AtLeast
}

/// <summary>Line spacing as a multiple of the normal line height or as a physical height.</summary>
/// <remarks>The rule and value are set together through <see cref="Multiple"/>, <see cref="Exact"/> or <see cref="AtLeast"/>.
/// The default value is an explicit zero multiple.</remarks>
public readonly struct OfficeLineSpacing : IEquatable<OfficeLineSpacing> {
    private readonly double _multiple;
    private readonly OfficeLength _height;

    private OfficeLineSpacing(OfficeLineSpacingRule rule, double multiple, OfficeLength height) {
        Rule = rule;
        _multiple = multiple;
        _height = height;
    }

    /// <summary>Gets how the value is interpreted.</summary>
    public OfficeLineSpacingRule Rule { get; }

    /// <summary>Gets the multiple when <see cref="Rule"/> is <see cref="OfficeLineSpacingRule.Multiple"/>, otherwise null.</summary>
    public double? MultipleValue => Rule == OfficeLineSpacingRule.Multiple ? _multiple : null;

    /// <summary>Gets the height for exact or minimum spacing, otherwise null.</summary>
    public OfficeLength? Height => Rule == OfficeLineSpacingRule.Multiple ? null : _height;

    /// <summary>Creates spacing as a multiple of the normal line height. One is single spacing.</summary>
    /// <param name="value">A finite, nonnegative multiple.</param>
    public static OfficeLineSpacing Multiple(double value) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D) {
            throw new ArgumentOutOfRangeException(nameof(value), "The multiple must be a finite, nonnegative number.");
        }
        return new OfficeLineSpacing(OfficeLineSpacingRule.Multiple, value, default);
    }

    /// <summary>Creates a fixed line height.</summary>
    /// <param name="height">A nonnegative height.</param>
    public static OfficeLineSpacing Exact(OfficeLength height) => Physical(OfficeLineSpacingRule.Exact, height);

    /// <summary>Creates a minimum line height.</summary>
    /// <param name="height">A nonnegative height.</param>
    public static OfficeLineSpacing AtLeast(OfficeLength height) => Physical(OfficeLineSpacingRule.AtLeast, height);

    private static OfficeLineSpacing Physical(OfficeLineSpacingRule rule, OfficeLength height) {
        if (height < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height), "The height cannot be negative.");
        return new OfficeLineSpacing(rule, 0D, height);
    }

    /// <inheritdoc />
    public bool Equals(OfficeLineSpacing other) => Rule == other.Rule && _multiple.Equals(other._multiple) && _height == other._height;

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OfficeLineSpacing other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() => unchecked(((int)Rule * 397 ^ _multiple.GetHashCode()) * 397 ^ _height.GetHashCode());

    /// <summary>Compares two spacing values, including their rule.</summary>
    public static bool operator ==(OfficeLineSpacing left, OfficeLineSpacing right) => left.Equals(right);

    /// <summary>Compares two spacing values, including their rule.</summary>
    public static bool operator !=(OfficeLineSpacing left, OfficeLineSpacing right) => !left.Equals(right);
}
