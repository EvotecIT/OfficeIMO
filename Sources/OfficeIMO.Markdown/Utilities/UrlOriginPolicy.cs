namespace OfficeIMO.Markdown;

internal static class UrlOriginPolicy {
    internal static bool IsAllowedHttpLink(MarkdownHtmlExportOptions? o, string? url) {
        if (!IsSafeLinkUrl(o, url)) return false;
        return IsAllowedHttpUrl(o, url, forImages: false);
    }

    internal static bool IsAllowedHttpImage(MarkdownHtmlExportOptions? o, string? url) {
        if (!IsSafeImageUrl(o, url)) return false;
        if (o == null) return true;
        var u = (url ?? string.Empty).Trim();
        if (u.Length == 0) return true;

        if (o.BlockExternalHttpImages) {
            // Treat "external" relative to BaseUri when available; otherwise, any absolute HTTP(S) image is external.
            // Relative images (including "/path") are not blocked by this option.
            if (NamesHttpHost(HtmlAttributeUrlEncoder.ReadAsBrowser(url!, o), o.BaseUri, out Uri? abs)) {
                var baseUri = o.BaseUri;
                if (abs == null || baseUri == null || !baseUri.IsAbsoluteUri || !IsHttpScheme(baseUri.Scheme) || !IsSameOrigin(baseUri, abs)) return false;
            }
        }

        return IsAllowedHttpUrl(o, url, forImages: true);
    }

    internal static string FilterAllowedImageSrcSet(MarkdownHtmlExportOptions? options, string? srcSet) {
        if (string.IsNullOrWhiteSpace(srcSet)) return string.Empty;

        var allowed = new System.Collections.Generic.List<string>();
        foreach (SrcSetCandidate candidate in SrcSetParser.Parse(srcSet)) {
            if (!IsAllowedHttpImage(options, candidate.Url) || !IsValidSrcSetDescriptor(candidate.Descriptor)) {
                continue;
            }

            allowed.Add(candidate.Descriptor.Length == 0
                ? candidate.Url
                : candidate.Url + " " + candidate.Descriptor);
        }

        return string.Join(", ", allowed);
    }

    private static bool IsAllowedHttpUrl(MarkdownHtmlExportOptions? o, string? url, bool forImages) {
        if (o == null) return true;
        var u = (url ?? string.Empty).Trim();
        if (u.Length == 0) return true;
        if (u.StartsWith("#", StringComparison.Ordinal)) return true; // fragment-only

        // Host allowlist (absolute HTTP(S) only).
        var allowHosts = forImages ? o.AllowedHttpImageHostsIfAny : o.AllowedHttpLinkHostsIfAny;
        bool restrict = forImages ? o.RestrictHttpImagesToBaseOrigin : o.RestrictHttpLinksToBaseOrigin;
        bool checkHosts = allowHosts != null && allowHosts.Count > 0;
        if (!restrict && !checkHosts) return true;

        u = HtmlAttributeUrlEncoder.ReadAsBrowser(url!, o);
        if (TryGetScheme(u, out string? explicitScheme)
            && (explicitScheme == "http" || explicitScheme == "https")
            && !IsWellFormedAbsoluteHttpUrl(u, explicitScheme)) {
            return false;
        }

        // Relative URLs are considered within base origin, and mailto and the like have no host.
        if (!NamesHttpHost(u, o.BaseUri, out Uri? abs)) return true;
        if (abs == null || checkHosts && !HostAllowList.IsAllowed(abs.Host, allowHosts!)) return false;
        if (!restrict) return true;

        var baseUri = o.BaseUri;
        if (baseUri == null || !baseUri.IsAbsoluteUri) return true;
        if (!IsHttpScheme(baseUri.Scheme)) return true; // don't attempt "origin" semantics for non-http(s) bases

        return IsSameOrigin(baseUri, abs);
    }

    private static bool IsSafeLinkUrl(MarkdownHtmlExportOptions? options, string? url) {
        string value = (url ?? string.Empty).Trim();
        if (value.Length == 0 || value.StartsWith("#", StringComparison.Ordinal)) return true;
        if (!TryGetScheme(value, out string? scheme)) return true;
        if (string.IsNullOrEmpty(scheme)) return true;

        if (scheme == "http"
            || scheme == "https"
            || scheme == "mailto"
            || scheme == "tel"
            || scheme == "ftp"
            || scheme == "urn") {
            return true;
        }

        return IsAdditionalAllowedScheme(options?.AdditionalAllowedLinkSchemesIfAny, scheme!);
    }

    // Kept apart from IsSafeLinkUrl, where the captured scheme would cost every link an allocation.
    private static bool IsAdditionalAllowedScheme(IEnumerable<string>? allowed, string scheme) =>
        allowed?.Any(candidate => string.Equals(candidate?.Trim(), scheme, StringComparison.OrdinalIgnoreCase)) == true;

    private static bool IsSafeImageUrl(MarkdownHtmlExportOptions? options, string? url) {
        string value = (url ?? string.Empty).Trim();
        if (value.Length == 0 || value.StartsWith("#", StringComparison.Ordinal)) return true;
        if (!TryGetScheme(value, out string? scheme)) return true;

        if (scheme == "http" || scheme == "https") {
            return IsWellFormedAbsoluteHttpUrl(value, scheme);
        }

        if (scheme == "cid") return true;
        return scheme == "data" && IsAllowedDataImage(value, options?.AllowTrustedSvgDataImages == true);
    }

    private static bool IsWellFormedAbsoluteHttpUrl(string value, string expectedScheme) {
        if (IsPlainHttpUrl(value, expectedScheme)) {
            return true;
        }

        return Uri.TryCreate(value, UriKind.Absolute, out Uri? uri)
            && uri != null
            && string.Equals(uri.Scheme, expectedScheme, StringComparison.OrdinalIgnoreCase)
            && !string.IsNullOrWhiteSpace(uri.Host);
    }

    // A scheme, a host of dot-separated ASCII labels that each start with a letter, and a path of
    // unreserved characters is always a valid URL, so the usual image address needs no Uri.
    private static bool IsPlainHttpUrl(string value, string scheme) {
        const int MaxPlainLength = 250;
        int hostStart = scheme.Length + 3;
        if (value.Length <= hostStart
            || value.Length > MaxPlainLength
            || string.CompareOrdinal(value, 0, scheme, 0, scheme.Length) != 0
            || string.CompareOrdinal(value, scheme.Length, "://", 0, 3) != 0) {
            return false;
        }

        int index = hostStart;
        int labelStart = hostStart;
        for (; index < value.Length && value[index] != '/'; index++) {
            char current = value[index];
            bool letter = current is (>= 'a' and <= 'z') or (>= 'A' and <= 'Z');
            if (index == labelStart ? !letter : !letter && current is not ((>= '0' and <= '9') or '.')) {
                return false;
            }

            if (current == '.') {
                labelStart = index + 1;
            } else if (index - labelStart >= 60) {
                return false;
            }
        }

        if (labelStart == index) {
            return false;
        }

        for (; index < value.Length; index++) {
            if (value[index] is not ((>= 'a' and <= 'z') or (>= 'A' and <= 'Z') or (>= '0' and <= '9') or '/' or '-' or '_' or '.')) {
                return false;
            }
        }

        return true;
    }

    private static bool TryGetScheme(string value, out string? scheme) {
        scheme = null;
        int colon = value.IndexOf(':');
        if (colon <= 0) return false;

        for (int i = 0; i < colon; i++) {
            if (value[i] is '/' or '?' or '#') return false;
        }

        // The scheme is the text before the colon without white space or control characters, lowercased.
        // Plain lowercase ASCII schemes, the usual case, are checked in place.
        bool plain = true;
        for (int i = 0; i < colon; i++) {
            char current = value[i];
            if (current is not ((>= 'a' and <= 'z') or (>= '0' and <= '9') or '+' or '-' or '.')) {
                plain = false;
                break;
            }
        }

        if (plain) {
            if (value[0] is < 'a' or > 'z') {
                scheme = string.Empty;
                return true;
            }

            scheme = colon switch {
                4 when string.CompareOrdinal(value, 0, "http", 0, 4) == 0 => "http",
                5 when string.CompareOrdinal(value, 0, "https", 0, 5) == 0 => "https",
                _ => value.Substring(0, colon)
            };
            return true;
        }

        var builder = new System.Text.StringBuilder(colon);
        for (int i = 0; i < colon; i++) {
            char current = value[i];
            if (char.IsWhiteSpace(current) || char.IsControl(current)) continue;
            builder.Append(char.ToLowerInvariant(current));
        }

        if (builder.Length == 0 || !char.IsLetter(builder[0])) {
            scheme = string.Empty;
            return true;
        }

        for (int i = 1; i < builder.Length; i++) {
            char current = builder[i];
            if (!char.IsLetterOrDigit(current) && current != '+' && current != '-' && current != '.') {
                scheme = string.Empty;
                return true;
            }
        }

        scheme = builder.ToString();
        return true;
    }

    private static bool IsAllowedDataImage(string value, bool allowTrustedSvg) {
        int comma = value.IndexOf(',');
        if (comma <= 5) return false;

        string metadata = value.Substring(5, comma - 5).Trim();
        int separator = metadata.IndexOf(';');
        string mediaType = (separator >= 0 ? metadata.Substring(0, separator) : metadata).Trim();
        string parameters = separator >= 0 ? metadata.Substring(separator + 1) : string.Empty;
        bool base64 = parameters.Split(';').Any(parameter => string.Equals(parameter.Trim(), "base64", StringComparison.OrdinalIgnoreCase));
        if (!base64) return false;

        return (allowTrustedSvg && mediaType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase))
            || mediaType.Equals("image/png", StringComparison.OrdinalIgnoreCase)
            || mediaType.Equals("image/jpeg", StringComparison.OrdinalIgnoreCase)
            || mediaType.Equals("image/gif", StringComparison.OrdinalIgnoreCase)
            || mediaType.Equals("image/webp", StringComparison.OrdinalIgnoreCase)
            || mediaType.Equals("image/bmp", StringComparison.OrdinalIgnoreCase)
            || mediaType.Equals("image/tiff", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsValidSrcSetDescriptor(string descriptor) {
        if (string.IsNullOrEmpty(descriptor)) return true;
        if (descriptor.IndexOfAny(new[] { ' ', '\t', '\r', '\n' }) >= 0 || descriptor.Length < 2) return false;

        char suffix = descriptor[descriptor.Length - 1];
        string number = descriptor.Substring(0, descriptor.Length - 1);
        if (suffix == 'w') {
            return int.TryParse(number, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int width)
                && width > 0;
        }

        return suffix == 'x'
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(number, System.Globalization.NumberStyles.AllowDecimalPoint, System.Globalization.CultureInfo.InvariantCulture, out double density)
            && density > 0
            && !double.IsInfinity(density)
            && !double.IsNaN(density);
    }

    /// <summary>
    /// Whether an address names a host to reach over HTTP. The URI is null when .NET can't read that host, which
    /// a browser may still do.
    /// </summary>
    private static bool NamesHttpHost(string address, Uri? baseUri, out Uri? uri) {
        // Protocol-relative URLs. Assume base scheme when known; fall back to https.
        if (address.StartsWith("//", StringComparison.Ordinal)) {
            address = (baseUri != null && baseUri.IsAbsoluteUri ? baseUri.Scheme : "https") + ":" + address;
        }

        uri = null;
        if (!address.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            && !address.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) return false;
        if (Uri.TryCreate(address, UriKind.Absolute, out Uri? parsed) && IsHttpScheme(parsed.Scheme) && parsed.Host.Length > 0
            && !parsed.Host.Any(char.IsWhiteSpace)) uri = parsed;
        return true;
    }

    private static bool IsHttpScheme(string? scheme)
        => "http".Equals(scheme, StringComparison.OrdinalIgnoreCase)
           || "https".Equals(scheme, StringComparison.OrdinalIgnoreCase);

    private static bool IsSameOrigin(Uri a, Uri b) {
        if (!string.Equals(a.Scheme, b.Scheme, StringComparison.OrdinalIgnoreCase)) return false;
        // The base can hold an international host as text, while the export writes its ASCII form. A trailing dot
        // makes another origin.
        if (!string.Equals(HostAllowList.ToAscii(a.Host), HostAllowList.ToAscii(b.Host), StringComparison.OrdinalIgnoreCase)) return false;
        return GetEffectivePort(a) == GetEffectivePort(b);
    }

    private static int GetEffectivePort(Uri u) {
        if (!u.IsDefaultPort) return u.Port;
        if ("http".Equals(u.Scheme, StringComparison.OrdinalIgnoreCase)) return 80;
        if ("https".Equals(u.Scheme, StringComparison.OrdinalIgnoreCase)) return 443;
        return u.Port;
    }
}
