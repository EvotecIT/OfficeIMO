using System.Globalization;
using System.Text;

namespace OfficeIMO.IWork;

/// <summary>Shared scalar validation for template-free iWork creation models.</summary>
internal static class IWorkCreationValidation {
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    internal static void ValidateName(string value, string name) {
        ArgumentNullException.ThrowIfNull(value, name);
        if (string.IsNullOrWhiteSpace(value) || value.Length > 128 || value.Any(char.IsControl))
            throw new ArgumentException("A name of at most 128 characters without controls is required.", name);
        StrictUtf8.GetByteCount(value);
    }

    internal static void ValidateFontName(string fontFamily) {
        ArgumentNullException.ThrowIfNull(fontFamily);
        if (string.IsNullOrWhiteSpace(fontFamily) || fontFamily.Length > 128 || fontFamily.Any(char.IsControl))
            throw new ArgumentException("A font name of at most 128 characters without control characters is required.", nameof(fontFamily));
        StrictUtf8.GetByteCount(fontFamily);
    }

    internal static string NormalizeText(string text, bool allowTabs = false) {
        ArgumentNullException.ThrowIfNull(text);
        string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
        if (normalized.Any(character => char.IsControl(character) && character != '\n' && !(allowTabs && character == '\t')))
            throw new ArgumentException(allowTabs ? "Text supports line breaks and tabs but no other control characters."
                : "Text supports line breaks but no other control characters.", nameof(text));
        // Invalid UTF-16 must not silently change to replacement glyphs when encoded.
        StrictUtf8.GetByteCount(normalized);
        return normalized;
    }

    internal static void ValidateFinite(float value, string name) {
        if (float.IsNaN(value) || float.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, "A finite value is required.");
    }

    internal static void ValidatePositive(float value, string name) {
        ValidateFinite(value, name);
        if (value <= 0) throw new ArgumentOutOfRangeException(name, "A positive value is required.");
    }

    internal static byte[] ReadImage(string path, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using FileStream stream = File.OpenRead(path);
        return ReadImage(stream, cancellationToken);
    }

    internal static byte[] ReadImage(Stream stream, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return OfficeIMO.Core.Internal.OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, OfficeIMO.Drawing.OfficeRasterGuards.MaxEncodedBytes);
    }

    internal static OfficeColor ValidateColor(OfficeColor? value, OfficeColor fallback, string name) {
        OfficeColor color = value ?? fallback;
        if (color.IsThemeRole || color.A != byte.MaxValue)
            throw new ArgumentException("An opaque RGB color is required; resolve theme colors before passing them.", name);
        return color;
    }
}
