namespace OfficeIMO.Email;

/// <summary>Checks and encodes values written into links.</summary>
internal static class MailMergeUrl {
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
        string url = value.Trim();
        return url.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase) || url.StartsWith("vbscript:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("data:", StringComparison.OrdinalIgnoreCase) && !(allowImageData &&
                url.StartsWith("data:image/", StringComparison.OrdinalIgnoreCase) && !url.StartsWith("data:image/svg", StringComparison.OrdinalIgnoreCase));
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
