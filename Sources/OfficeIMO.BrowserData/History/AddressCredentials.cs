namespace OfficeIMO.BrowserData;

/// <summary>
/// Takes user names and passwords out of an address. Settings hold whatever a person typed, so this also covers addresses without a
/// scheme, with backslashes, behind a prefix such as "view-source:" and inside another address, percent-encoded or not. When it isn't
/// clear where a password ends, more is removed rather than less.
/// </summary>
internal static class AddressCredentials {
    // What follows these is content or a name, not a host.
    private static readonly string[] WithoutHost = { "about:", "data:", "javascript:", "mailto:" };

    internal static string Remove(string address) {
        int lastAt = Last(address, 0, address.Length, '@', out int lastLength);
        if (lastAt < 0 && address.IndexOf(':') < 0) return address;
        var result = new StringBuilder(address.Length);
        int position = 0;
        bool isFirst = true, isHost = !WithoutHost.Any(scheme => address.TrimStart().StartsWith(scheme, StringComparison.OrdinalIgnoreCase));
        bool isEncoded = false, isAfterTwoSlashes = false;
        while (true) {
            // An encoded slash can be part of a password, unless the whole address is encoded.
            int end = Delimiter(address, position, includeEncoded: !isHost || isEncoded);
            string cut = string.Empty;
            if (isHost) {
                int at = Last(address, position, end, '@', out int length);
                int port = isAfterTwoSlashes && at < 0 ? NamedPort(address, position, end) : -1;
                if (port >= 0) {
                    // "name:pass/word@host" isn't a valid address, but it still has a password.
                    (at, length) = lastAt >= end ? (lastAt, lastLength) : (-1, 0);
                    if (at < 0) cut = address.Substring(position, port - position);
                }
                if (at >= 0) {
                    position = at + length;
                    continue;
                }
                if (port < 0) cut = address.Substring(position, end - position);
            } else cut = address.Substring(position, end - position);
            result.Append(cut);
            if (end >= address.Length) return result.ToString();

            int next = end, slashes = 0;
            bool onlySlashes = true;
            isEncoded = address[end] == '%';
            while (next < address.Length) {
                int slash = Math.Max(Length(address, next, '/'), Length(address, next, '\\'));
                int other = slash > 0 ? 0 : Math.Max(Length(address, next, '?'), Length(address, next, '#'));
                if (slash > 0) slashes++;
                else if (other > 0) onlySlashes = false;
                else if (address[next] != ' ') break;
                next += Math.Max(1, slash + other);
            }
            result.Append(address, end, next - end);
            isHost = onlySlashes && (isFirst && cut.Trim().Length == 0 || EndsWithScheme(cut, slashes));
            isAfterTwoSlashes = slashes > 1;
            (isFirst, position) = (false, next);
        }
    }

    /// <summary>Whether a colon ends the text, and it isn't the one of a drive such as "C:\".</summary>
    private static bool EndsWithScheme(string text, int slashes) {
        text = text.TrimEnd();
        int colon = Last(text, 0, text.Length, ':', out int length);
        return colon > (slashes > 1 ? 0 : 1) && colon + length == text.Length;
    }

    /// <summary>The colon in front of something that can't be a port, or -1.</summary>
    private static int NamedPort(string address, int start, int end) {
        if (start >= end) return -1;
        int bracket = address.LastIndexOf(']', end - 1, end - start);
        int colon = Last(address, bracket < 0 ? start : bracket, end, ':', out int length);
        if (colon < 0) return -1;
        for (int index = colon + length; index < end; index++) if (address[index] is not (>= '0' and <= '9' or ' ')) return colon;
        return -1;
    }

    private static int Delimiter(string address, int start, bool includeEncoded) {
        for (int index = start; index < address.Length; index++) {
            if (address[index] is '/' or '\\' or '?' or '#') return index;
            if (includeEncoded && address[index] == '%' && (Length(address, index, '/') > 0 || Length(address, index, '\\') > 0 || Length(address, index, '?') > 0 || Length(address, index, '#') > 0)) return index;
        }
        return address.Length;
    }

    private static int Last(string address, int start, int end, char character, out int length) {
        for (int index = end - 1; index >= start; index--) {
            length = Length(address, index, character);
            if (length > 0 && index + length <= end) return index;
        }
        length = 0;
        return -1;
    }

    /// <summary>The length of a character at a place, plain or percent-encoded once or more often, or 0 when it is another one.</summary>
    private static int Length(string address, int index, char character) {
        if (address[index] == character) return 1;
        if (address[index] != '%') return 0;
        int code = index + 1;
        while (string.CompareOrdinal(address, code, "25", 0, 2) == 0) code += 2;
        return code + 2 <= address.Length && string.Compare(address, code, ((int)character).ToString("X2", CultureInfo.InvariantCulture), 0, 2, StringComparison.OrdinalIgnoreCase) == 0
            ? code + 2 - index : 0;
    }
}
