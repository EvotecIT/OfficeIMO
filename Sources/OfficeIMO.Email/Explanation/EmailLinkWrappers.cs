namespace OfficeIMO.Email;

/// <summary>
/// Reads the destination of links that a mail gateway rewrote to pass through its own checking service: Microsoft Defender
/// Safe Links and Proofpoint URL Defense. The destination is part of the link, so nothing is requested.
/// </summary>
internal static class EmailLinkWrappers {
    // A message can pass more than one gateway, which wraps an already wrapped link.
    private const int MaxLayers = 3;

    private static readonly string[] SafeLinksDomains = {
        ".safelinks.protection.outlook.com", ".safelinks.protection.office365.us", ".safelinks.protection.partner.outlook.cn"
    };

    /// <summary>
    /// Returns the destination of a wrapped link and the service's host, or the link itself with a null host when it is not
    /// wrapped or the destination cannot be read.
    /// </summary>
    internal static EmailLinkTarget Unwrap(string value, EmailLinkTarget link, out string? wrapper) => Unwrap(value, link, out wrapper, out _);

    /// <summary>Also says whether the link still wraps a destination that was not read.</summary>
    internal static EmailLinkTarget Unwrap(string value, EmailLinkTarget link, out string? wrapper, out bool unread) {
        wrapper = null;
        unread = false;
        for (int layer = 0; ; layer++) {
            string? inner = ReadDestination(value, link, out bool wraps);
            EmailLinkTarget? target = inner == null || layer == MaxLayers ? null : EmailLinkTarget.Parse(inner);
            if (target == null) {
                unread = wraps;
                break;
            }
            wrapper ??= link.Host;
            value = inner!;
            link = target;
        }
        return link;
    }

    // "wraps" is true for a link of a service that rewrites links, as opposed to another page of its host.
    private static string? ReadDestination(string value, EmailLinkTarget link, out bool wraps) {
        wraps = false;
        // Only the service's own host names count, so another host cannot pose as a wrapper and hide where it leads.
        if (link.Scheme is not ("http" or "https") || link.UserName != null) return null;
        bool safeLinks = SafeLinksDomains.Any(domain => link.Host.EndsWith(domain, StringComparison.Ordinal));
        if (!safeLinks && link.Host is not ("urldefense.com" or "urldefense.us" or "urldefense.proofpoint.com")) return null;

        value = EmailLinkTarget.RemoveIgnored(value);
        // A link without a scheme starts at its slashes; a colon further on belongs to the destination.
        int start = EmailLinkTarget.StartsWithHost(value) ? 0 : value.IndexOf(':') + 1;
        while (start < value.Length && value[start] is '/' or '\\') start++;
        while (start < value.Length && value[start] is not ('/' or '\\' or '?' or '#')) start++;
        string rest = value.Substring(start);
        wraps = safeLinks ? ReadRawParameter(rest, "url") != null
            : rest.Length > 3 && rest[0] == '/' && rest[1] == 'v' && char.IsDigit(rest[2]) && rest[3] == '/';
        if (safeLinks) return ReadParameter(rest, "url");

        if (rest.StartsWith("/v3/__", StringComparison.Ordinal)) {
            int end = rest.LastIndexOf("__;", StringComparison.Ordinal);
            if (end < 6) return null;
            string destination = rest.Substring(6, end - 6);
            // "*" stands for characters that are kept apart. In a host name that would leave the destination unknown.
            EmailLinkTarget? target = EmailLinkTarget.Parse(destination);
            return target == null || target.Host.IndexOf('*') >= 0 ? null : destination;
        }
        if (rest.StartsWith("/v2/url?", StringComparison.Ordinal)) {
            // Version 2 writes "%" as "-" and "/" as "_".
            string? encoded = ReadRawParameter(rest, "u");
            return encoded == null ? null : Uri.UnescapeDataString(encoded.Replace('-', '%').Replace('_', '/'));
        }
        return rest.StartsWith("/v1/url?", StringComparison.Ordinal) ? ReadParameter(rest, "u") : null;
    }

    private static string? ReadParameter(string rest, string name) =>
        ReadRawParameter(rest, name) is { } value ? Uri.UnescapeDataString(value) : null;

    private static string? ReadRawParameter(string rest, string name) {
        int query = rest.IndexOf('?');
        if (query < 0) return null;
        int fragment = rest.IndexOf('#', query);
        string parameters = rest.Substring(query + 1, (fragment < 0 ? rest.Length : fragment) - query - 1);
        foreach (string parameter in parameters.Split('&')) {
            if (parameter.Length > name.Length && parameter[name.Length] == '=' && parameter.StartsWith(name, StringComparison.OrdinalIgnoreCase)) {
                return parameter.Substring(name.Length + 1);
            }
        }
        return null;
    }
}
