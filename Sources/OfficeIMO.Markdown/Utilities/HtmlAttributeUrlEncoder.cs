using OfficeIMO.Html;

namespace OfficeIMO.Markdown;

internal static class HtmlAttributeUrlEncoder {
    internal static string Encode(string? url) {
        return Encode(url, null);
    }

    internal static string Encode(string? url, MarkdownHtmlExportOptions? options) {
        if (string.IsNullOrEmpty(url)) {
            return string.Empty;
        }

        return System.Net.WebUtility.HtmlEncode(Normalize(url!, options));
    }

    internal static string EncodeSrcSet(string? srcSet) {
        return EncodeSrcSet(srcSet, null);
    }

    internal static string EncodeSrcSet(string? srcSet, MarkdownHtmlExportOptions? options) {
        if (string.IsNullOrWhiteSpace(srcSet)) {
            return string.Empty;
        }

        var encodedCandidates = new System.Collections.Generic.List<string>();
        foreach (SrcSetCandidate candidate in SrcSetParser.Parse(srcSet)) {
            string encodedUrl = Encode(candidate.Url, options);
            string encodedDescriptors = System.Net.WebUtility.HtmlEncode(candidate.Descriptor);
            encodedCandidates.Add(encodedDescriptors.Length == 0 ? encodedUrl : encodedUrl + " " + encodedDescriptors);
        }

        return string.Join(", ", encodedCandidates);
    }

    /// <summary>
    /// Returns the address a browser reads from the output of <see cref="Encode(string?, MarkdownHtmlExportOptions?)"/>.
    /// The output decides, because its escapes can remove a separator that the source has, or keep one.
    /// </summary>
    internal static string ReadAsBrowser(string url, MarkdownHtmlExportOptions? options) =>
        DecodeHost(HtmlWebAddress.Read(Normalize(url, options), null));

    // Browsers also read a host with percent escapes. The escapes of ASCII characters stay, and .NET refuses those hosts.
    private static string DecodeHost(string address) {
        if (address.IndexOf('%') < 0) return address;
        int start = address.StartsWith("//", System.StringComparison.Ordinal) ? 2
            : address.StartsWith("http://", System.StringComparison.OrdinalIgnoreCase) ? 7
            : address.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) ? 8 : -1;
        if (start < 0) return address;
        int end = start;
        while (end < address.Length && address[end] is not ('/' or '?' or '#')) {
            if (address[end++] == '@') start = end;
        }

        var host = new System.Text.StringBuilder(address.Length).Append(address, 0, start);
        var bytes = new System.Collections.Generic.List<byte>();
        for (int index = start; index <= end; index++) {
            if (index + 2 < end && address[index] == '%' && IsHex(address[index + 1]) && IsHex(address[index + 2])) {
                byte value = System.Convert.ToByte(address.Substring(index + 1, 2), 16);
                if (value > 0x7F) {
                    bytes.Add(value);
                    index += 2;
                    continue;
                }
            }

            if (bytes.Count > 0) {
                host.Append(System.Text.Encoding.UTF8.GetString(bytes.ToArray()));
                bytes.Clear();
            }

            if (index < end) host.Append(address[index]);
        }

        return host.Append(address, end, address.Length - end).ToString();
    }

    private static string Normalize(string url, MarkdownHtmlExportOptions? options) => NormalizeUrl(
        url,
        options?.NormalizeUrlHostsToIdn != false,
        options?.PercentEncodeTildeInUrlAttributes == true);

    private static string NormalizeUrl(string value, bool normalizeHostsToIdn, bool percentEncodeTilde) {
        if (string.IsNullOrEmpty(value)) {
            return string.Empty;
        }

        if (TryNormalizeAbsoluteUrl(value, normalizeHostsToIdn, percentEncodeTilde, out var normalized)) {
            return normalized;
        }

        return PercentEncodeRelativeUrl(value, percentEncodeTilde);
    }

    private static bool TryNormalizeAbsoluteUrl(string value, bool normalizeHostsToIdn, bool percentEncodeTilde, out string normalized) {
        normalized = string.Empty;
        var schemeSeparator = value.IndexOf("://", System.StringComparison.Ordinal);
        var isProtocolRelative = schemeSeparator < 0 &&
            value.Length >= 2 &&
            value[0] == '/' &&
            value[1] == '/';
        if (schemeSeparator <= 0 && !isProtocolRelative) {
            return false;
        }

        var authorityStart = isProtocolRelative ? 2 : schemeSeparator + 3;
        var authorityEnd = value.Length;
        for (var i = authorityStart; i < value.Length; i++) {
            var current = value[i];
            if (current == '/' || current == '?' || current == '#') {
                authorityEnd = i;
                break;
            }
        }

        // Only a bracketed host or a host to convert to its ASCII form is rewritten.
        if (authorityEnd == authorityStart
            || (value.IndexOf('[', authorityStart, authorityEnd - authorityStart) < 0
                && (!normalizeHostsToIdn || !ContainsNonAscii(value, authorityStart, authorityEnd)))) {
            return false;
        }

        var authority = value.Substring(authorityStart, authorityEnd - authorityStart);
        bool hasBracketedHost = HasBracketedAuthorityHost(authority);
        if (!hasBracketedHost && (!normalizeHostsToIdn || !ContainsNonAscii(authority))) {
            return false;
        }

        var builder = new System.Text.StringBuilder(value.Length);
        if (isProtocolRelative) {
            builder.Append("//");
        } else {
            builder.Append(value, 0, schemeSeparator).Append("://");
        }

        builder.Append(normalizeHostsToIdn ? NormalizeAuthorityHost(authority) : authority);
        builder.Append(PercentEncodeRelativeUrl(value.Substring(authorityEnd), percentEncodeTilde));
        normalized = builder.ToString();
        return true;
    }

    private static bool HasBracketedAuthorityHost(string authority) {
        var userInfoEnd = authority.LastIndexOf('@');
        var hostStart = userInfoEnd >= 0 ? userInfoEnd + 1 : 0;
        return hostStart < authority.Length
            && authority[hostStart] == '['
            && authority.IndexOf(']', hostStart + 1) > hostStart;
    }

    private static string NormalizeAuthorityHost(string authority) {
        var userInfoEnd = authority.LastIndexOf('@');
        var hostStart = userInfoEnd >= 0 ? userInfoEnd + 1 : 0;
        var hostEnd = authority.Length;

        if (hostStart < authority.Length && authority[hostStart] == '[') {
            var bracketEnd = authority.IndexOf(']', hostStart + 1);
            if (bracketEnd >= 0) {
                hostEnd = bracketEnd + 1;
            }
        } else {
            var colon = authority.LastIndexOf(':');
            if (colon > hostStart) {
                hostEnd = colon;
            }
        }

        var prefix = authority.Substring(0, hostStart);
        var host = authority.Substring(hostStart, hostEnd - hostStart);
        var suffix = authority.Substring(hostEnd);
        if (host.Length == 0 || host[0] == '[' || !ContainsNonAscii(host)) {
            return authority;
        }

        var labels = host.Split('.');
        for (var i = 0; i < labels.Length; i++) {
            if (!ContainsNonAscii(labels[i])) {
                continue;
            }

            try {
                labels[i] = new System.Globalization.IdnMapping().GetAscii(labels[i]);
            } catch {
                return authority;
            }
        }

        return prefix + string.Join(".", labels) + suffix;
    }

    private static bool ContainsNonAscii(string value) => ContainsNonAscii(value, 0, value.Length);

    private static bool ContainsNonAscii(string value, int start, int end) {
        for (var i = start; i < end; i++) {
            if (value[i] > 0x7F) {
                return true;
            }
        }

        return false;
    }

    private static string PercentEncodeRelativeUrl(string value, bool percentEncodeTilde) {
        // A URL of ASCII characters that are all kept, the usual case, comes back unchanged. '%' is
        // kept whether or not hex digits follow it.
        int firstEncoded = 0;
        while (firstEncoded < value.Length
            && value[firstEncoded] <= 0x7F
            && !ShouldPercentEncodeAsciiUrlCharacter(value[firstEncoded], percentEncodeTilde)) {
            firstEncoded++;
        }

        if (firstEncoded == value.Length) {
            return value;
        }

        var builder = new System.Text.StringBuilder(value.Length);
        for (var i = 0; i < value.Length; i++) {
            var current = value[i];
            if (current == '%' && i + 2 < value.Length && IsHex(value[i + 1]) && IsHex(value[i + 2])) {
                builder.Append('%');
                builder.Append(value[i + 1]);
                builder.Append(value[i + 2]);
                i += 2;
                continue;
            }

            if (current <= 0x7F) {
                if (ShouldPercentEncodeAsciiUrlCharacter(current, percentEncodeTilde)) {
                    AppendPercentEncodedByte(builder, (byte)current);
                } else {
                    builder.Append(current);
                }
                continue;
            }

            string scalar;
            if (char.IsHighSurrogate(current) && i + 1 < value.Length && char.IsLowSurrogate(value[i + 1])) {
                scalar = value.Substring(i, 2);
                i++;
            } else {
                scalar = current.ToString();
            }

            var bytes = System.Text.Encoding.UTF8.GetBytes(scalar);
            for (var b = 0; b < bytes.Length; b++) {
                AppendPercentEncodedByte(builder, bytes[b]);
            }
        }

        return builder.ToString();
    }

    private static bool ShouldPercentEncodeAsciiUrlCharacter(char value, bool percentEncodeTilde) =>
        value <= 0x20
        || (percentEncodeTilde && value == '~')
        || value == '\''
        || value == '"'
        || value == '<'
        || value == '>'
        || value == '\\'
        || value == '['
        || value == ']'
        || value == '^'
        || value == '`'
        || value == '{'
        || value == '|'
        || value == '}';

    private static void AppendPercentEncodedByte(System.Text.StringBuilder builder, byte value) {
        builder.Append('%');
        builder.Append(value.ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
    }

    private static bool IsHex(char value) =>
        (value >= '0' && value <= '9')
        || (value >= 'A' && value <= 'F')
        || (value >= 'a' && value <= 'f');
}
