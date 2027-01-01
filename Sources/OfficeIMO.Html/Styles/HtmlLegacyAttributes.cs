using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Reads the values of obsolete presentational HTML attributes, which are looser than CSS values.</summary>
internal static class HtmlLegacyAttributes {
    /// <summary>Applies the HTML Standard's rules for parsing a legacy color value, such as bgcolor or font color.</summary>
    internal static bool TryColor(string? value, out OfficeColor color) {
        color = default;
        if (string.IsNullOrEmpty(value)) return false;
        string text = value!.Trim();
        if (text.Equals("transparent", StringComparison.OrdinalIgnoreCase)) return false;
        if (text.Length > 0 && char.IsLetter(text[0]) && text.All(char.IsLetter)
            && OfficeColor.TryParse(text, OfficeColorSyntax.Css, out color)) return true;
        if (text.Length == 4 && text[0] == '#' && text.Skip(1).All(IsHexDigit)
            && OfficeColor.TryParse(text, OfficeColorSyntax.Css, out color)) return true;
        if (text.Length > 128) text = text.Substring(0, 128);
        if (text.StartsWith("#", StringComparison.Ordinal)) text = text.Substring(1);
        var digits = new System.Text.StringBuilder(text.Length + 2);
        foreach (char character in text) digits.Append(IsHexDigit(character) ? character : '0');
        while (digits.Length == 0 || digits.Length % 3 != 0) digits.Append('0');
        int length = digits.Length / 3;
        string[] parts = { digits.ToString(0, length), digits.ToString(length, length), digits.ToString(length * 2, length) };
        if (length > 8) {
            parts = parts.Select(part => part.Substring(length - 8)).ToArray();
            length = 8;
        }
        while (length > 2 && parts.All(part => part[0] == '0')) {
            parts = parts.Select(part => part.Substring(1)).ToArray();
            length--;
        }
        if (length > 2) parts = parts.Select(part => part.Substring(0, 2)).ToArray();
        color = OfficeColor.FromRgb(Component(parts[0]), Component(parts[1]), Component(parts[2]));
        return true;

        static byte Component(string part) => byte.Parse(part, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
    }

    /// <summary>Reads a non-negative pixel count such as cellpadding, ignoring trailing text.</summary>
    internal static bool TryPixels(string? value, out double pixels) {
        pixels = 0D;
        if (value == null) return false;
        string text = value.Trim();
        int length = 0;
        while (length < text.Length && text[length] is >= '0' and <= '9') length++;
        if (length == 0 || length > 6) return false;
        pixels = int.Parse(text.Substring(0, length), NumberStyles.None, CultureInfo.InvariantCulture);
        return true;
    }

    /// <summary>Whether a length or percentage such as width="0", "0px" or "0.0%" is zero, which then means no value.</summary>
    internal static bool IsZero(string value) {
        string text = value.Trim();
        int length = 0;
        while (length < text.Length && text[length] is ('0' or '.')) length++;
        return text.IndexOf('0', 0, length) >= 0 && (length == text.Length || text[length] is (< '0' or > '9'));
    }

    /// <summary>Maps a font size attribute, absolute or relative to 3, to its CSS keyword.</summary>
    internal static string? FontSizeKeyword(string? value) {
        if (value == null) return null;
        string text = value.Trim();
        int sign = text.StartsWith("+", StringComparison.Ordinal) ? 1 : text.StartsWith("-", StringComparison.Ordinal) ? -1 : 0;
        if (!TryPixels(sign == 0 ? text : text.Substring(1), out double number)) return null;
        int size = (int)Math.Max(1D, Math.Min(7D, sign == 0 ? number : 3D + sign * number));
        return size switch {
            1 => "x-small",
            2 => "small",
            3 => "medium",
            4 => "large",
            5 => "x-large",
            6 => "xx-large",
            _ => "xxx-large"
        };
    }

    private static bool IsHexDigit(char character) =>
        character is >= '0' and <= '9' or >= 'a' and <= 'f' or >= 'A' and <= 'F';
}
