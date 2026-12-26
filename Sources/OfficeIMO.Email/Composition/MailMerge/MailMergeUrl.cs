namespace OfficeIMO.Email;

/// <summary>Checks and encodes values written into links.</summary>
internal static class MailMergeUrl {
    // Raster images only. SVG and other XML can hold scripts.
    private static readonly string[] ImageData = new[] { "png", "jpeg", "jpg", "gif", "webp", "bmp", "x-icon", "avif" }
        .SelectMany(type => new[] { "data:image/" + type + ";", "data:image/" + type + "," }).ToArray();

    /// <summary>Returns a value that supplies a whole address, or throws when following it could run code.</summary>
    internal static string RequireSafe(string value, string fieldName) {
        string url = value.Trim();
        if (url.Any(char.IsControl) || HasUnsafeScheme(url, allowImageData: true))
            throw new InvalidDataException("The value of '" + fieldName + "' is not a safe link address.");
        return url;
    }

    /// <summary>Throws when a finished address could run code.</summary>
    internal static void RequireSafeScheme(string url) {
        if (HasUnsafeScheme(url, allowImageData: true)) throw new InvalidDataException("The merged values make an unsafe link address.");
    }

    internal static bool HasUnsafeScheme(string value, bool allowImageData) {
        // Browsers ignore control characters before an address and line breaks and tabs anywhere in it.
        var normalized = new StringBuilder(32);
        foreach (char character in value) {
            if (char.IsControl(character) || normalized.Length == 0 && char.IsWhiteSpace(character)) continue;
            normalized.Append(character);
            if (normalized.Length == 32) break;
        }
        string url = normalized.ToString();
        if (url.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase) || url.StartsWith("vbscript:", StringComparison.OrdinalIgnoreCase)) return true;
        return url.StartsWith("data:", StringComparison.OrdinalIgnoreCase) &&
            !(allowImageData && ImageData.Any(type => url.StartsWith(type, StringComparison.OrdinalIgnoreCase)));
    }

    /// <summary>Encodes a value that is one part of an address, such as a query value.</summary>
    internal static string EncodePart(string value) {
        // Uri.EscapeDataString has a length limit on .NET Framework and rejects unpaired surrogates there.
        var result = new StringBuilder(value.Length);
        foreach (byte item in Encoding.UTF8.GetBytes(value)) {
            char character = (char)item;
            if (character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '-' or '.' or '_' or '~') result.Append(character);
            else result.Append('%').Append(item.ToString("X2", CultureInfo.InvariantCulture));
        }
        return result.ToString();
    }
}
