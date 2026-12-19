namespace OfficeIMO.OpenDocument;

/// <summary>ODF RGB color serialized as `#RRGGBB`.</summary>
/// <remarks>Public members take <see cref="OfficeColor"/>; ODF colors carry no alpha, so opacity is a separate property.</remarks>
internal readonly struct OdfColor : IEquatable<OdfColor> {
    private readonly string? _hex;

    /// <summary>Creates a color from red, green, and blue components.</summary>
    public OdfColor(byte red, byte green, byte blue) {
        _hex = "#" + red.ToString("X2", CultureInfo.InvariantCulture) + green.ToString("X2", CultureInfo.InvariantCulture) + blue.ToString("X2", CultureInfo.InvariantCulture);
    }

    private OdfColor(string hex) {
        _hex = hex;
    }

    /// <summary>Parses `#RRGGBB` or `RRGGBB`.</summary>
    public static OdfColor Parse(string value) {
        ArgumentNullException.ThrowIfNull(value);
        string hex = value.Trim();
        if (!hex.StartsWith("#", StringComparison.Ordinal)) hex = "#" + hex;
        if (hex.Length != 7 || !int.TryParse(hex.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)) {
            throw new FormatException("ODF colors must use RRGGBB hexadecimal notation.");
        }
        return new OdfColor(hex.ToUpperInvariant());
    }

    /// <summary>Attempts to parse <c>#RRGGBB</c> or <c>RRGGBB</c> without throwing.</summary>
    public static bool TryParse(string? value, out OdfColor color) {
        color = default;
        if (string.IsNullOrWhiteSpace(value)) return false;
        string hex = value!.Trim();
        if (!hex.StartsWith("#", StringComparison.Ordinal)) hex = "#" + hex;
        if (hex.Length != 7 || !int.TryParse(hex.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)) return false;
        color = new OdfColor(hex.ToUpperInvariant());
        return true;
    }

    /// <summary>Writes a shared color as an ODF color. Alpha is not stored. ODF has no color theme, so a theme role becomes its color in <see cref="OfficeTheme.Default"/>.</summary>
    public static implicit operator OdfColor(OfficeColor color) {
        color = color.Resolve(OfficeTheme.Default);
        return new OdfColor(color.R, color.G, color.B);
    }

    /// <summary>Reads an ODF color as an opaque shared color.</summary>
    public static implicit operator OfficeColor(OdfColor color) {
        string hex = color.ToString();
        return OfficeColor.FromRgb(
            byte.Parse(hex.Substring(1, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
            byte.Parse(hex.Substring(3, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
            byte.Parse(hex.Substring(5, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
    }

    /// <summary>Formats a shared color as <c>#RRGGBB</c>, or null.</summary>
    public static string? Format(OfficeColor? color) => color.HasValue ? ((OdfColor)color.Value).ToString() : null;

    /// <summary>Parses an attribute value as a shared color, or null when it is missing.</summary>
    public static OfficeColor? ParseOfficeColor(string? value) => value == null ? null : (OfficeColor)Parse(value);

    /// <inheritdoc />
    public override string ToString() => _hex ?? "#000000";
    /// <inheritdoc />
    public bool Equals(OdfColor other) => string.Equals(ToString(), other.ToString(), StringComparison.Ordinal);
    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OdfColor other && Equals(other);
    /// <inheritdoc />
    public override int GetHashCode() => StringComparer.Ordinal.GetHashCode(ToString());
}
