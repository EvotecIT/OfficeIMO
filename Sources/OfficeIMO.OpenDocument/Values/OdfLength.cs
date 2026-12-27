namespace OfficeIMO.OpenDocument;

/// <summary>Preserves an ODF length's invariant lexical representation.</summary>
/// <remarks>Public members take <see cref="OfficeLength"/>; this type keeps authored units for round trips.</remarks>
internal readonly struct OdfLength : IEquatable<OdfLength> {
    // Lengths past the 32-bit twip range (about 37 km) cannot describe a document and overflow Word's units.
    private const double MaximumPoints = int.MaxValue / 20D;
    private readonly string? _value;

    private OdfLength(string value) {
        _value = value;
    }

    /// <summary>Creates a length from an ODF lexical value such as `2.54cm` or `12pt`.</summary>
    public static OdfLength Parse(string value) {
        ArgumentNullException.ThrowIfNull(value);
        return new OdfLength(value.Trim());
    }

    /// <summary>Creates a centimeter length.</summary>
    public static OdfLength Centimeters(double value) => new OdfLength(value.ToString("0.###", CultureInfo.InvariantCulture) + "cm");
    /// <summary>Creates an inch length.</summary>
    public static OdfLength Inches(double value) => new OdfLength(value.ToString("0.###", CultureInfo.InvariantCulture) + "in");
    /// <summary>Creates a point length.</summary>
    public static OdfLength Points(double value) => new OdfLength(value.ToString("0.###", CultureInfo.InvariantCulture) + "pt");

    /// <summary>Formats a shared length with the shortest exact unit: centimeters, then points, then inches.</summary>
    public static OdfLength From(OfficeLength length) {
        long emus = length.ToEmus();
        decimal points = emus / 12700m;
        if (points == decimal.Round(points, 3)) return new OdfLength(points.ToString("0.###", CultureInfo.InvariantCulture) + "pt");
        decimal centimeters = emus / 360000m;
        if (centimeters == decimal.Round(centimeters, 3)) return new OdfLength(centimeters.ToString("0.###", CultureInfo.InvariantCulture) + "cm");
        decimal inches = emus / 914400m;
        if (inches == decimal.Round(inches, 4)) return new OdfLength(inches.ToString("0.####", CultureInfo.InvariantCulture) + "in");
        return new OdfLength(decimal.Round(centimeters, 6).ToString("0.######", CultureInfo.InvariantCulture) + "cm");
    }

    /// <summary>Formats a shared length for an attribute, or null.</summary>
    public static string? Format(OfficeLength? length) => length.HasValue ? From(length.Value).ToString() : null;

    /// <summary>Writes a shared length as an ODF length.</summary>
    public static implicit operator OdfLength(OfficeLength length) => From(length);

    /// <summary>Converts an absolute ODF length to a shared length.</summary>
    /// <exception cref="FormatException">The value is relative, such as a percentage.</exception>
    public OfficeLength ToOfficeLength() {
        if (TryToOfficeLength(out OfficeLength length)) return length;
        throw new FormatException($"ODF length '{ToString()}' is not an absolute length.");
    }

    /// <summary>Converts an absolute ODF length to a shared length without throwing for relative values.</summary>
    public bool TryToOfficeLength(out OfficeLength length) {
        string lexical = ToString().Trim();
        if (lexical.EndsWith("pc", StringComparison.OrdinalIgnoreCase)) {
            if (TryToPoints(out double picaPoints)) { length = OfficeLength.Points(picaPoints); return true; }
            length = default;
            return false;
        }
        if (lexical.Length > 0 && char.IsLetter(lexical[lexical.Length - 1]) && OfficeLength.TryParse(lexical, out length)) return true;
        length = default;
        return false;
    }

    /// <summary>Returns the shared length, or null when the value is missing or relative.</summary>
    public static OfficeLength? ToOfficeLength(OdfLength? value) =>
        value.HasValue && value.Value.TryToOfficeLength(out OfficeLength length) ? length : null;

    /// <summary>Parses an attribute value as a shared length, or null when it is missing or relative.</summary>
    public static OfficeLength? ParseOfficeLength(string? value) =>
        string.IsNullOrWhiteSpace(value) ? null : ToOfficeLength(Parse(value!));

    /// <summary>Reads an attribute value of a file in points, or null when it is missing, relative or no length.</summary>
    internal static double? ReadPoints(string? value) {
        try {
            return ParseOfficeLength(value)?.ToPoints();
        } catch (Exception exception) when (exception is FormatException or ArgumentException or OverflowException) {
            return null;
        }
    }

    /// <summary>Converts this absolute ODF length to points.</summary>
    public double ToPoints() {
        string lexical = ToString();
        if (!TryReadNumberAndUnit(lexical, out double value, out string unit)) {
            throw new FormatException($"ODF length '{lexical}' is not an absolute numeric length.");
        }
        switch (unit) {
            case "pt": return value;
            case "in": return value * 72D;
            case "cm": return value * 72D / 2.54D;
            case "mm": return value * 72D / 25.4D;
            case "pc": return value * 12D;
            default: throw new NotSupportedException($"ODF length unit '{unit}' cannot be converted to points.");
        }
    }

    /// <summary>Attempts to convert an absolute ODF length to points without throwing for relative or unsupported units.</summary>
    public bool TryToPoints(out double points) {
        if (!TryReadNumberAndUnit(ToString(), out double value, out string unit)) {
            points = 0D;
            return false;
        }
        double factor;
        switch (unit) {
            case "pt": factor = 1D; break;
            case "in": factor = 72D; break;
            case "cm": factor = 72D / 2.54D; break;
            case "mm": factor = 72D / 25.4D; break;
            case "pc": factor = 12D; break;
            case "" when value == 0D: factor = 1D; break; // Zero needs no unit.
            default: points = 0D; return false;
        }
        points = value * factor;
        if (Math.Abs(points) <= MaximumPoints) return true;
        points = 0D;
        return false;
    }

    /// <summary>Converts this absolute ODF length to centimeters.</summary>
    public double ToCentimeters() => ToPoints() * 2.54D / 72D;

    /// <inheritdoc />
    public override string ToString() => _value ?? "0cm";
    /// <inheritdoc />
    public bool Equals(OdfLength other) => string.Equals(ToString(), other.ToString(), StringComparison.Ordinal);
    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OdfLength other && Equals(other);
    /// <inheritdoc />
    public override int GetHashCode() => StringComparer.Ordinal.GetHashCode(ToString());

    private static bool TryReadNumberAndUnit(string lexical, out double value, out string unit) {
        int split = 0;
        while (split < lexical.Length && (char.IsDigit(lexical[split]) || lexical[split] == '-' || lexical[split] == '+' || lexical[split] == '.')) split++;
        value = 0D;
        if (split == 0 || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lexical.Substring(0, split), NumberStyles.Float, CultureInfo.InvariantCulture, out value) || double.IsNaN(value) || double.IsInfinity(value)) {
            unit = string.Empty;
            return false;
        }
        unit = lexical.Substring(split).ToLowerInvariant();
        return true;
    }
}
