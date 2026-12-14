namespace OfficeIMO.Rtf;

/// <summary>How an RTF preferred table or cell width is interpreted.</summary>
public enum RtfTableWidthKind {
    /// <summary>The renderer picks the width.</summary>
    Auto,

    /// <summary>A physical width.</summary>
    Length,

    /// <summary>A percentage of the containing width.</summary>
    Percent
}

/// <summary>An RTF preferred table or cell width: automatic, a physical length or a percentage.</summary>
/// <remarks>The kind and value are assigned together. Lengths are stored in twips and percentages in fiftieths of a percent.</remarks>
public readonly struct RtfTableWidth : IEquatable<RtfTableWidth> {
    private readonly OfficeLength _length;
    private readonly double _percent;

    private RtfTableWidth(RtfTableWidthKind kind, OfficeLength length, double percent) {
        Kind = kind;
        _length = length;
        _percent = percent;
    }

    /// <summary>A width the renderer picks.</summary>
    public static RtfTableWidth Auto => default;

    /// <summary>How the width is interpreted.</summary>
    public RtfTableWidthKind Kind { get; }

    /// <summary>The physical width, or null for another kind.</summary>
    public OfficeLength? LengthValue => Kind == RtfTableWidthKind.Length ? _length : null;

    /// <summary>The percentage, where 50 means half of the containing width, or null for another kind.</summary>
    public double? PercentValue => Kind == RtfTableWidthKind.Percent ? _percent : null;

    /// <summary>Creates a physical width.</summary>
    public static RtfTableWidth Length(OfficeLength value) {
        if (value < OfficeLength.Zero || value.ToTwips() > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(value), "The width must be non-negative and fit RTF's range.");
        return new RtfTableWidth(RtfTableWidthKind.Length, value, 0);
    }

    /// <summary>Creates a percentage of the containing width; 50 means 50%.</summary>
    public static RtfTableWidth Percent(double value) {
        if (!(value >= 0 && value <= int.MaxValue / 50d))
            throw new ArgumentOutOfRangeException(nameof(value), "The percentage must be non-negative and fit RTF's range.");
        return new RtfTableWidth(RtfTableWidthKind.Percent, default, value);
    }

    internal static (int? Value, RtfTableWidthUnit? Unit) ToNative(RtfTableWidth? width) => width?.Kind switch {
        null => (null, null),
        RtfTableWidthKind.Length => (RtfNativeUnits.Twips(width.Value._length), RtfTableWidthUnit.Twips),
        RtfTableWidthKind.Percent => ((int)Math.Round(width.Value._percent * 50d, MidpointRounding.AwayFromZero), RtfTableWidthUnit.Percent),
        _ => (null, RtfTableWidthUnit.Auto)
    };

    /// <summary>Reads the width and unit controls as written; a value without a unit has no meaning in RTF.</summary>
    internal static RtfTableWidth? FromNative(int? value, RtfTableWidthUnit? unit) => unit switch {
        RtfTableWidthUnit.Auto => Auto,
        RtfTableWidthUnit.Twips when value.HasValue => new RtfTableWidth(RtfTableWidthKind.Length, RtfNativeUnits.FromTwips(value.Value), 0),
        RtfTableWidthUnit.Percent when value.HasValue => new RtfTableWidth(RtfTableWidthKind.Percent, default, value.Value / 50d),
        _ => null
    };

    /// <inheritdoc />
    public bool Equals(RtfTableWidth other) => Kind == other.Kind && _length == other._length && _percent.Equals(other._percent);

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is RtfTableWidth other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() => unchecked(((int)Kind * 397 ^ _length.GetHashCode()) * 397 ^ _percent.GetHashCode());

    /// <summary>Compares two widths, including their kind.</summary>
    public static bool operator ==(RtfTableWidth left, RtfTableWidth right) => left.Equals(right);

    /// <summary>Compares two widths, including their kind.</summary>
    public static bool operator !=(RtfTableWidth left, RtfTableWidth right) => !left.Equals(right);
}
