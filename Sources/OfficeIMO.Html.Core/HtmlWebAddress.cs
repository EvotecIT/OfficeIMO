namespace OfficeIMO.Html;

/// <summary>
/// Reads an address the way browsers do on a web page. They skip line breaks and tabs, read a backslash as a
/// slash, and accept any number of slashes before a host. Addresses in the usual form are returned as written.
/// </summary>
internal static class HtmlWebAddress {
    private static readonly char[] Skipped = { '\t', '\r', '\n' };
    private static readonly char[] QueryOrFragment = { '?', '#' };

    /// <summary>Returns the address with its host written as <c>//host</c> or <c>scheme://host</c>.</summary>
    /// <remarks>A path such as <c>\\server\share</c> names a file unless the page itself comes from the web.</remarks>
    internal static string Read(string value, Uri? baseUri) {
        string address = RemoveSkipped(value);
        int start = 0;
        string prefix = string.Empty;
        if (address.Length < 2 || !IsSlash(address[0]) || !IsSlash(address[1])) {
            string? scheme = GetScheme(address);
            if (scheme == null || !IsWebScheme(scheme)) return address;
            start = scheme.Length + 1;
            prefix = address.Substring(0, start);
        } else if (IsUncPath(address) && !(baseUri != null && baseUri.IsAbsoluteUri && IsWebScheme(baseUri.Scheme))) {
            return address;
        }

        int host = start;
        while (host < address.Length && IsSlash(address[host])) host++;
        if (prefix.Length > 0 && host - start < 2 && baseUri != null && baseUri.IsAbsoluteUri
            && prefix.Length == baseUri.Scheme.Length + 1 && prefix.StartsWith(baseUri.Scheme, StringComparison.OrdinalIgnoreCase)) {
            // With the scheme of the page, "https:page" is a relative address. It may hold a colon of its own.
            string relative = address.Substring(start);
            return host > start || relative.Length == 0 || relative[0] is '?' or '#' ? relative : "./" + relative;
        }

        int end = address.IndexOfAny(QueryOrFragment, host);
        if (end < 0) end = address.Length;
        if (host - start == 2 && address.IndexOf('\\', start, end - start) < 0) return address;
        return prefix + "//" + address.Substring(host, end - host).Replace('\\', '/') + address.Substring(end);
    }

    /// <summary>Returns the scheme an address starts with, or null for a relative address.</summary>
    internal static string? GetScheme(string address) {
        for (int index = 0; index < address.Length; index++) {
            char current = address[index];
            if (current == ':') return index == 0 ? null : address.Substring(0, index);
            bool isLetter = current is >= 'a' and <= 'z' or >= 'A' and <= 'Z';
            if (!isLetter && (index == 0 || !(current is >= '0' and <= '9' or '+' or '-' or '.'))) return null;
        }

        return null;
    }

    internal static bool IsUncPath(string address) => address.Length >= 2 && address[0] == '\\' && address[1] == '\\';

    private static bool IsSlash(char value) => value is '/' or '\\';

    private static bool IsWebScheme(string scheme) =>
        scheme.Equals("https", StringComparison.OrdinalIgnoreCase) || scheme.Equals("http", StringComparison.OrdinalIgnoreCase)
        || scheme.Equals("ftp", StringComparison.OrdinalIgnoreCase) || scheme.Equals("ws", StringComparison.OrdinalIgnoreCase)
        || scheme.Equals("wss", StringComparison.OrdinalIgnoreCase);

    private static string RemoveSkipped(string value) {
        int start = 0;
        int end = value.Length;
        while (start < end && IsOuterSpace(value[start])) start++;
        while (end > start && IsOuterSpace(value[end - 1])) end--;
        if (value.IndexOfAny(Skipped, start, end - start) < 0) return value.Substring(start, end - start);
        var kept = new System.Text.StringBuilder(end - start);
        for (int index = start; index < end; index++) {
            if (value[index] is not ('\t' or '\r' or '\n')) kept.Append(value[index]);
        }

        return kept.ToString();
    }

    private static bool IsOuterSpace(char value) => value <= ' ' || char.IsWhiteSpace(value);
}
