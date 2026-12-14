namespace OfficeIMO.Rtf;

/// <summary>How an RTF line-spacing value is interpreted.</summary>
public enum RtfLineSpacingRule {
    /// <summary>The renderer's natural line height.</summary>
    Automatic,

    /// <summary>A multiple of single spacing.</summary>
    Multiple,

    /// <summary>A minimum line height that taller text can enlarge.</summary>
    AtLeast,

    /// <summary>A fixed line height that taller text does not enlarge.</summary>
    Exact
}

/// <summary>RTF line spacing: automatic, a line multiple, or a minimum or exact line height.</summary>
/// <remarks>The rule and value are assigned together. Multiples are stored in 240ths of a line and heights in twips.</remarks>
public readonly struct RtfLineSpacing : IEquatable<RtfLineSpacing> {
    private readonly double _multiple;
    private readonly OfficeLength _height;

    private RtfLineSpacing(RtfLineSpacingRule rule, double multiple, OfficeLength height) {
        Rule = rule;
        _multiple = multiple;
        _height = height;
    }

    /// <summary>The renderer's natural line height. It replaces spacing inherited from a style.</summary>
    public static RtfLineSpacing Automatic => default;

    /// <summary>How the value is interpreted.</summary>
    public RtfLineSpacingRule Rule { get; }

    /// <summary>The line multiple, or null for another rule.</summary>
    public double? MultipleValue => Rule == RtfLineSpacingRule.Multiple ? _multiple : null;

    /// <summary>The minimum or exact line height, or null for another rule.</summary>
    public OfficeLength? Height => Rule is RtfLineSpacingRule.AtLeast or RtfLineSpacingRule.Exact ? _height : null;

    /// <summary>Creates spacing as a multiple of single spacing; 1.5 means one and a half lines.</summary>
    public static RtfLineSpacing Multiple(double value) {
        if (!(value >= 1d / 480d && value <= int.MaxValue / 240d))
            throw new ArgumentOutOfRangeException(nameof(value), "The line multiple must be positive and fit RTF's range.");
        return new RtfLineSpacing(RtfLineSpacingRule.Multiple, value, default);
    }

    /// <summary>Creates a minimum line height.</summary>
    public static RtfLineSpacing AtLeast(OfficeLength height) => Physical(RtfLineSpacingRule.AtLeast, height);

    /// <summary>Creates an exact line height.</summary>
    public static RtfLineSpacing Exact(OfficeLength height) => Physical(RtfLineSpacingRule.Exact, height);

    private static RtfLineSpacing Physical(RtfLineSpacingRule rule, OfficeLength height) {
        long twips = height.ToTwips();
        if (twips < 1 || twips > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(height), "The line height must be at least one twip and fit RTF's range.");
        return new RtfLineSpacing(rule, 0, height);
    }

    /// <summary>The <c>\sl</c> and <c>\slmult</c> values of a spacing; a fixed height is negative in RTF.</summary>
    internal static (int? Value, bool? Multiple) ToNative(RtfLineSpacing? spacing) => spacing?.Rule switch {
        null => (null, null),
        RtfLineSpacingRule.Multiple => ((int)Math.Round(spacing.Value._multiple * 240d, MidpointRounding.AwayFromZero), true),
        RtfLineSpacingRule.AtLeast => (RtfNativeUnits.Twips(spacing.Value._height), false),
        RtfLineSpacingRule.Exact => (-RtfNativeUnits.Twips(spacing.Value._height), false),
        _ => (0, null)
    };

    /// <summary>Reads <c>\sl</c> and <c>\slmult</c> as written; a missing <c>\sl</c> means no authored spacing.</summary>
    internal static RtfLineSpacing? FromNative(int? value, bool? multiple) {
        if (!value.HasValue) return null;
        if (value.Value == 0) return Automatic;
        if (multiple == true) return new RtfLineSpacing(RtfLineSpacingRule.Multiple, Math.Abs((double)value.Value) / 240d, default);
        return new RtfLineSpacing(value.Value < 0 ? RtfLineSpacingRule.Exact : RtfLineSpacingRule.AtLeast, 0,
            OfficeLength.Emus(Math.Abs((long)value.Value) * 635L));
    }

    /// <inheritdoc />
    public bool Equals(RtfLineSpacing other) => Rule == other.Rule && _multiple.Equals(other._multiple) && _height == other._height;

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is RtfLineSpacing other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() => unchecked(((int)Rule * 397 ^ _multiple.GetHashCode()) * 397 ^ _height.GetHashCode());

    /// <summary>Compares two spacings, including their rule.</summary>
    public static bool operator ==(RtfLineSpacing left, RtfLineSpacing right) => left.Equals(right);

    /// <summary>Compares two spacings, including their rule.</summary>
    public static bool operator !=(RtfLineSpacing left, RtfLineSpacing right) => !left.Equals(right);
}
