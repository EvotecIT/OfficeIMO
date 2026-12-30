using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Shared parsing of absolute VML lengths, as image dimensions in the Word model's 96-DPI pixels or as points.</summary>
internal static class WordVmlImageGeometry {
    // Longer lengths can't be a drawing on a page and would not fit the length type.
    private const double LongestPixels = 1e9;

    internal static double? ReadDimension(string? style, string name) {
        foreach (string declaration in (style ?? string.Empty).Split(';')) {
            var pair = declaration.Split(':');
            if (pair.Length != 2 || !string.Equals(pair[0].Trim(), name, StringComparison.OrdinalIgnoreCase)) continue;
            if (TryRead(pair[1], out double number, out double factor) && number >= 0) return number * factor;
        }
        return null;
    }

    /// <summary>The length in points, or <see langword="null"/> for text that isn't an absolute length.</summary>
    internal static double? ReadPoints(string? value) =>
        value == null || !TryRead(value, out double number, out double factor) ? null : factor == PixelsPerPoint ? number : number * factor / PixelsPerPoint;

    /// <summary>Reads a crop value: a part of 65536 with the suffix <c>f</c>, a percentage or a plain fraction.</summary>
    internal static bool TryReadFraction(string text, out double value) {
        string number = text.Trim();
        double divisor = 1;
        if (number.EndsWith("f", StringComparison.OrdinalIgnoreCase)) divisor = 65536;
        else if (number.EndsWith("%", StringComparison.Ordinal)) divisor = 100;
        if (divisor > 1) number = number.Substring(0, number.Length - 1);
        bool valid = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        value /= divisor;
        return valid;
    }

    private const double PixelsPerPoint = 96d / 72d;

    // Word reads a length without a unit as pixels.
    private static bool TryRead(string text, out double number, out double factor) {
        string value = text.Trim();
        factor = 1;
        foreach (var unit in new[] { ("pt", PixelsPerPoint), ("px", 1d), ("in", 96d), ("cm", 96d / 2.54d), ("mm", 96d / 25.4d), ("pc", 16d), ("emu", 1d / 9525d) }) {
            if (!value.EndsWith(unit.Item1, StringComparison.OrdinalIgnoreCase)) continue;
            factor = unit.Item2;
            value = value.Substring(0, value.Length - unit.Item1.Length);
            break;
        }
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number) &&
            Math.Abs(number * factor) <= LongestPixels;
    }
}
