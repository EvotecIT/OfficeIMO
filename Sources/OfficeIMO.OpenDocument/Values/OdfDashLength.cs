namespace OfficeIMO.OpenDocument;

/// <summary>A dash or gap length: an absolute length, or a percentage of the stroke width.</summary>
public readonly struct OdfDashLength : IEquatable<OdfDashLength> {
    private OdfDashLength(OfficeLength? length, double? percent) {
        Length = length;
        Percent = percent;
    }

    /// <summary>The absolute length, or null when the value is a percentage.</summary>
    public OfficeLength? Length { get; }

    /// <summary>The percentage of the stroke width, or null when the value is absolute.</summary>
    public double? Percent { get; }

    /// <summary>Creates an absolute dash length.</summary>
    public static OdfDashLength Absolute(OfficeLength length) => new OdfDashLength(length, null);

    /// <summary>Creates a dash length relative to the stroke width; 100 is one stroke width.</summary>
    public static OdfDashLength OfStrokeWidth(double percent) {
        if (double.IsNaN(percent) || double.IsInfinity(percent)) throw new ArgumentOutOfRangeException(nameof(percent));
        return new OdfDashLength(null, percent);
    }

    /// <summary>Uses an absolute length.</summary>
    public static implicit operator OdfDashLength(OfficeLength length) => Absolute(length);

    internal string ToLexical() => Percent.HasValue
        ? Percent.Value.ToString("0.###", CultureInfo.InvariantCulture) + "%"
        : OdfLength.From(Length ?? OfficeLength.Zero).ToString();

    internal static OdfDashLength Parse(string lexical) {
        string text = lexical.Trim();
        if (text.EndsWith("%", StringComparison.Ordinal)) {
            return OfStrokeWidth(OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(
                text.Substring(0, text.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture));
        }
        return Absolute(OdfLength.Parse(text).ToOfficeLength());
    }

    internal double ToPoints(double strokeWidth) => Percent.HasValue ? Percent.Value / 100D * strokeWidth : (Length ?? OfficeLength.Zero).ToPoints();

    /// <inheritdoc />
    public bool Equals(OdfDashLength other) => Length == other.Length && Percent == other.Percent;
    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OdfDashLength other && Equals(other);
    /// <inheritdoc />
    public override int GetHashCode() => unchecked((Length?.GetHashCode() ?? 0) * 397 ^ (Percent?.GetHashCode() ?? 0));
    /// <inheritdoc />
    public override string ToString() => ToLexical();
}
