namespace OfficeIMO.BrowserData;

/// <summary>
/// Makes sure that a home or startup page never has the user name and password of a host. It doesn't look for passwords, so a query
/// such as "?password=x" stays. It returns only an address without "@", or one where each "@" has an ordinary meaning. Everything else
/// is left out.
/// </summary>
internal static class PageAddress {
    private static readonly string[] WithUser = { "https://", "http://", "ftp://" };
    private static readonly char[] AfterHost = { '/', '\\', '?', '#' };

    /// <summary>The address without a user name and password, or null when it isn't certain that nothing of these is left.</summary>
    /// <param name="address">An address as a person typed it.</param>
    /// <param name="isShortened">Whether the query string and fragment are missing because they could have a password.</param>
    internal static string? WithoutPassword(string address, out bool isShortened) {
        isShortened = false;
        string scheme = WithUser.FirstOrDefault(name => address.StartsWith(name, StringComparison.OrdinalIgnoreCase)) ?? string.Empty;
        bool isFile = address.StartsWith("file:///", StringComparison.OrdinalIgnoreCase);
        if (scheme.Length == 0 && !isFile) return HasAt(address) ? null : address;

        // The colon of a drive, as in "file:///C:/", has an ordinary meaning too.
        int start = !isFile ? scheme.Length : address.Length > 10 && address[9] == ':' && address[10] == '/' ? 10 : 7;
        int end = isFile ? start : address.IndexOfAny(AfterHost, start);
        if (end < 0) end = address.Length;
        string host = address.Substring(start, end - start), rest = address.Substring(end);
        int user = host.LastIndexOf('@');
        host = host.Substring(user + 1);
        // Without a proper host this could be the first part of a password that has a slash.
        if (!isFile && !IsHost(host) && (HasAt(address) || host.IndexOf(':') >= 0)) return null;
        string before = address.Substring(0, start) + host;
        if (IsOrdinary(rest) || !HasAt(rest)) return before + rest;

        // "name:123/more@host" looks like a host and port, and "name:a@b/more@host" like a host after a user name.
        int query = rest.IndexOfAny(new[] { '?', '#' });
        if (query < 0 || user >= 0 || host.IndexOf(':') >= 0 || !IsOrdinary(rest.Substring(0, query))) return null;
        isShortened = true;
        return before + rest.Substring(0, query);

        // An "@" belongs to a user name only behind a colon or two slashes.
        bool IsOrdinary(string text) {
            text = Decode(text);
            return (text.IndexOf('@') < 0 || user < 0 && host.IndexOf(':') < 0) && text.IndexOf(':') < 0 && text.IndexOf("//", StringComparison.Ordinal) < 0;
        }
    }

    internal static bool HasAt(string text) => Decode(text).IndexOf('@') >= 0;

    /// <summary>A name or an IPv6 address, with or without a port.</summary>
    private static bool IsHost(string text) {
        int bracket = text.StartsWith("[", StringComparison.Ordinal) ? text.IndexOf(']') : -1, colon = text.IndexOf(':', bracket + 1);
        string name = colon < 0 ? text : text.Substring(0, colon), port = colon < 0 ? "0" : text.Substring(colon + 1);
        if (port.Length is 0 or > 5 || !port.All(static character => character is >= '0' and <= '9')) return false;
        return bracket > 0
            ? bracket == name.Length - 1 && name.Skip(1).Take(bracket - 1).All(static character => character is ':' or '.' || Uri.IsHexDigit(character))
            : name.Length > 0 && name.All(static character => char.IsLetterOrDigit(character) || character is '.' or '-' or '_');
    }

    /// <summary>The text with every percent-encoding resolved, however often it was applied, and with "/" for "\". Only for looking at.</summary>
    private static string Decode(string text) {
        var result = new StringBuilder(text.Length);
        foreach (char character in text) {
            result.Append(character);
            // Each round removes two characters, so this stays quick for any text.
            while (result.Length > 2 && result[result.Length - 3] == '%' && Uri.IsHexDigit(result[result.Length - 2]) && Uri.IsHexDigit(result[result.Length - 1])) {
                int code = Uri.FromHex(result[result.Length - 2]) * 16 + Uri.FromHex(result[result.Length - 1]);
                result.Length -= 3;
                result.Append((char)code);
            }
        }
        return result.Replace('\\', '/').ToString();
    }
}
