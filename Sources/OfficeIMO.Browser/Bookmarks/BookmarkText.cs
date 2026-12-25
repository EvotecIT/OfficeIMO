namespace OfficeIMO.Browser;

/// <summary>Text, address and date helpers the formats share.</summary>
internal static class BookmarkText {
    private static readonly DateTimeOffset UnixEpoch = new(1970, 1, 1, 0, 0, 0, TimeSpan.Zero);
    private static readonly DateTimeOffset WindowsEpoch = new(1601, 1, 1, 0, 0, 0, TimeSpan.Zero);

    /// <summary>Replaces surrogates without a partner, which no UTF-8 file can hold.</summary>
    internal static string Valid(string text) {
        StringBuilder? valid = null;
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            if (char.IsHighSurrogate(character) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1])) {
                valid?.Append(character).Append(text[index + 1]);
                index++;
            } else if (char.IsSurrogate(character)) {
                valid ??= new StringBuilder(text, 0, index, text.Length);
                valid.Append('\uFFFD');
            } else valid?.Append(character);
        }
        return valid?.ToString() ?? text;
    }

    /// <summary>Removes the control characters XML and HTML can't hold.</summary>
    internal static string Printable(string text) {
        StringBuilder? printable = null;
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            bool keep = character >= ' ' && character is not ('\uFFFE' or '\uFFFF') || character is '\t' or '\n' or '\r';
            if (!keep) printable ??= new StringBuilder(text, 0, index, text.Length);
            else printable?.Append(character);
        }
        return printable?.ToString() ?? text;
    }

    /// <summary>A folder name in a "/" separated path, with "/" and "\" in the name escaped.</summary>
    internal static string PathSegment(string title) => title.Replace("\\", "\\\\").Replace("/", "\\/");

    internal static DateTimeOffset? FromUnixMicroseconds(long microseconds) => After(UnixEpoch, microseconds);

    internal static DateTimeOffset? FromWindowsMicroseconds(long microseconds) => After(WindowsEpoch, microseconds);

    private static DateTimeOffset? After(DateTimeOffset epoch, long microseconds) {
        if (microseconds <= 0) return null;
        long latest = (DateTimeOffset.MaxValue.UtcTicks - epoch.UtcTicks) / 10;
        return microseconds > latest ? null : epoch.AddTicks(microseconds * 10);
    }

    internal static long ToUnixMicroseconds(DateTimeOffset value) => (value.UtcTicks - UnixEpoch.UtcTicks) / 10;

    internal static long ToWindowsMicroseconds(DateTimeOffset value) => (value.UtcTicks - WindowsEpoch.UtcTicks) / 10;

    internal static long ToUnixSeconds(DateTimeOffset value) => (value.UtcTicks - UnixEpoch.UtcTicks) / TimeSpan.TicksPerSecond;

    internal static string Iso(DateTimeOffset value) => value.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss.FFFFFF'Z'", CultureInfo.InvariantCulture);

    /// <summary>The scheme of an address in lowercase, or null when it has none.</summary>
    internal static string? Scheme(string url) {
        int colon = url.IndexOf(':');
        if (colon < 1 || !IsLetter(url[0])) return null;
        for (int index = 1; index < colon; index++)
            if (!IsLetter(url[index]) && url[index] is not (>= '0' and <= '9' or '+' or '-' or '.')) return null;
        return url.Substring(0, colon).ToLowerInvariant();
    }

    private static bool IsLetter(char character) => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z';

    /// <summary>
    /// The form used to compare addresses: scheme and host in lowercase, no default port, and "/" for an empty path. The rest,
    /// query and fragment included, stays exact, because sites are free to treat it as different. Other schemes compare exactly.
    /// </summary>
    internal static string ComparisonKey(string url) {
        url = url.Trim();
        string? scheme = Scheme(url);
        if (scheme is not ("http" or "https" or "ftp") || string.CompareOrdinal(url, scheme.Length, "://", 0, 3) != 0) return url;
        int start = scheme.Length + 3;
        int end = url.IndexOfAny(new[] { '/', '?', '#' }, start);
        if (end < 0) end = url.Length;
        string authority = url.Substring(start, end - start);
        // A user name in front of the host keeps its case.
        int host = authority.LastIndexOf('@') + 1;
        string user = authority.Substring(0, host);
        authority = authority.Substring(host).ToLowerInvariant();
        string port = scheme == "http" ? ":80" : scheme == "https" ? ":443" : ":21";
        if (authority.EndsWith(port, StringComparison.Ordinal)) authority = authority.Substring(0, authority.Length - port.Length);
        else if (authority.EndsWith(":", StringComparison.Ordinal)) authority = authority.Substring(0, authority.Length - 1);
        string rest = url.Substring(end);
        return scheme + "://" + user + authority + (rest.StartsWith("/", StringComparison.Ordinal) ? rest : "/" + rest);
    }
}
