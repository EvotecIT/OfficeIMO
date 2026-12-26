namespace OfficeIMO.Email;

/// <summary>
/// Reads the destination of links that a mail gateway rewrote to pass through its own checking service: Microsoft Defender
/// Safe Links and Proofpoint URL Defense. The destination is part of the link, so nothing is requested. A Mimecast link has
/// only a key to a destination that the service keeps, so it is recognized and never decoded.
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
    internal static EmailLinkTarget Unwrap(string value, EmailLinkTarget link, out string? wrapper, out bool unread) =>
        Unwrap(ref value, link, out wrapper, out unread);

    /// <summary>Gets the whole destination of a wrapped link, or null when it is not wrapped or cannot be read. Anything can be in it.</summary>
    internal static string? FindDestination(string value) {
        if (EmailLinkTarget.Parse(value) is not { } link) return null;
        Unwrap(ref value, link, out string? wrapper, out bool unread);
        return wrapper == null || unread ? null : value;
    }

    /// <summary>Tells quickly whether a text can have a link that <see cref="FindDestination"/> reads.</summary>
    internal static bool MayBeIn(string text) => text.IndexOf("safelinks.", StringComparison.OrdinalIgnoreCase) >= 0 ||
        text.IndexOf("urldefense.", StringComparison.OrdinalIgnoreCase) >= 0;

    private static EmailLinkTarget Unwrap(ref string value, EmailLinkTarget link, out string? wrapper, out bool unread) {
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

    // "wraps" is true for a link of a service that rewrites links, as opposed to another page of its host. A link is decoded
    // only when it has the form the service writes; anything in doubt stays undecoded.
    private static string? ReadDestination(string value, EmailLinkTarget link, out bool wraps) {
        wraps = false;
        // Only the service's own host names count, so another host cannot pose as a wrapper and hide where it leads.
        if (link.Scheme is not ("http" or "https")) return null;
        bool safeLinks = SafeLinksDomains.Any(domain => link.Host.EndsWith(domain, StringComparison.Ordinal));
        bool mimecast = IsMimecastHost(link.Host);
        if (!safeLinks && !mimecast && link.Host is not ("urldefense.com" or "urldefense.us" or "urldefense.proofpoint.com")) return null;

        value = EmailLinkTarget.RemoveIgnored(value);
        // A link without a scheme starts at its slashes; a colon further on belongs to the destination.
        int start = EmailLinkTarget.StartsWithHost(value) ? 0 : value.IndexOf(':') + 1;
        while (start < value.Length && value[start] is '/' or '\\') start++;
        int end = start;
        while (end < value.Length && value[end] is not ('/' or '\\' or '?' or '#')) end++;
        string authority = value.Substring(start, end - start);
        string rest = value.Substring(end);
        if (safeLinks || mimecast) {
            wraps = rest.Split('#')[0].Trim('/').Length > 0;
        } else {
            string path = rest.Replace('\\', '/');
            wraps = path.Length > 3 && path[0] == '/' && path[1] == 'v' && char.IsDigit(path[2]) && path[3] == '/';
        }
        // Some Mimecast links name a domain in "domain=", which anyone can change without breaking the link.
        if (mimecast) return null;
        // The services write no port, user or encoded host, and no backslashes, which browsers rewrite.
        if (authority.IndexOfAny(new[] { ':', '@', '%' }) >= 0 || value.IndexOf('\\') >= 0) return null;

        if (safeLinks) {
            // The address is "/", or "/ap/..." for links opened from Office documents and Teams.
            return ReadParameter(rest, "url", path => path is "" or "/" || path.StartsWith("/ap/", StringComparison.Ordinal) && !HasDotSegment(path));
        }
        if (rest.StartsWith("/v3/__", StringComparison.Ordinal)) {
            int close = rest.LastIndexOf("__;", StringComparison.Ordinal);
            if (close < 6) return null;
            string destination = rest.Substring(6, close - 6);
            // The service writes "#" as "*", so a "#" here starts a fragment that the service never receives.
            int query = destination.IndexOf('?');
            if (destination.IndexOf('#') >= 0 || HasDotSegment(query < 0 ? destination : destination.Substring(0, query))) return null;
            // "*" stands for characters that are kept apart. In a host name that would leave the destination unknown.
            EmailLinkTarget? target = EmailLinkTarget.Parse(destination);
            if (target == null || target.Host.IndexOf('*') >= 0) return null;
            if (destination.IndexOf('*') < 0) return destination;
            string? restored = RestoreCharacters(destination, rest.Substring(close + 3));
            if (restored == null || EmailLinkTarget.Parse(restored) is not { } whole || whole.Host != target.Host) return null;
            int pathEnd = restored.IndexOfAny(new[] { '?', '#' });
            return HasDotSegment(pathEnd < 0 ? restored : restored.Substring(0, pathEnd)) ? null : restored;
        }
        if (ReadRawParameter(rest, "u", path => path == "/v2/url") is { } encoded) {
            // Version 2 writes "%" as "-" and "/" as "_".
            return Uri.UnescapeDataString(encoded.Replace('-', '%').Replace('_', '/'));
        }
        return ReadParameter(rest, "u", path => path == "/v1/url");
    }

    /// <summary>
    /// Puts back the characters that version 3 keeps after the address, in base64 up to the first "!". "*" stands for the next
    /// one, and "**" with a letter, digit, "-" or "_" for the next 2 to 65. An address that does not use them exactly is not read.
    /// </summary>
    private static string? RestoreCharacters(string address, string rest) {
        const string lengths = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
        int end = rest.IndexOf('!');
        if (end < 0) return null;
        string kept;
        try {
            string encoded = rest.Substring(0, end).TrimEnd('=').Replace('-', '+').Replace('_', '/');
            kept = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(Convert.FromBase64String(encoded.PadRight((encoded.Length + 3) / 4 * 4, '=')));
        } catch (Exception exception) when (exception is FormatException or DecoderFallbackException) {
            return null;
        }
        // Whether the service counts a surrogate pair as one character or two is not known.
        if (kept.Any(character => char.IsControl(character) || char.IsSurrogate(character))) return null;
        var result = new StringBuilder(address.Length + kept.Length);
        int used = 0;
        for (int index = 0; index < address.Length; index++) {
            if (address[index] != '*') {
                result.Append(address[index]);
                continue;
            }
            int count = 1;
            if (index + 1 < address.Length && address[index + 1] == '*') {
                count = index + 2 < address.Length ? lengths.IndexOf(address[index + 2]) + 2 : 0;
                if (count < 2) return null;
                index += 2;
            }
            if (count > kept.Length - used) return null;
            result.Append(kept, used, count);
            used += count;
        }
        return used == kept.Length ? result.ToString() : null;
    }

    // protect-eu.mimecast.com and eu-protect.mimecast.com, or url.uk.m.mimecastprotect.com since 2024.
    private static bool IsMimecastHost(string host) {
        if (host.StartsWith("url.", StringComparison.Ordinal)) return host.EndsWith(".mimecastprotect.com", StringComparison.Ordinal);
        const string domain = ".mimecast.com";
        if (!host.EndsWith(domain, StringComparison.Ordinal)) return false;
        string name = host.Substring(0, host.Length - domain.Length);
        return name.IndexOf('.') < 0 && (name.StartsWith("protect-", StringComparison.Ordinal) || name.EndsWith("-protect", StringComparison.Ordinal));
    }

    private static bool HasDotSegment(string path) =>
        path.IndexOf("/..", StringComparison.Ordinal) >= 0 || path.IndexOf("%2e", StringComparison.OrdinalIgnoreCase) >= 0;

    private static string? ReadParameter(string rest, string name, Func<string, bool> isServicePath) =>
        ReadRawParameter(rest, name, isServicePath) is { } value ? Uri.UnescapeDataString(value) : null;

    // The value of the one parameter with this name in the query, which ends at the first "#". A parameter that is repeated
    // or whose name is written differently leaves open which destination the service takes.
    private static string? ReadRawParameter(string rest, string name, Func<string, bool> isServicePath) {
        int fragment = rest.IndexOf('#');
        if (fragment >= 0) rest = rest.Substring(0, fragment);
        int query = rest.IndexOf('?');
        if (query < 0 || !isServicePath(rest.Substring(0, query))) return null;
        string? found = null;
        foreach (string parameter in rest.Substring(query + 1).Split('&')) {
            int equals = parameter.IndexOf('=');
            string written = equals < 0 ? parameter : parameter.Substring(0, equals);
            if (!Uri.UnescapeDataString(written).Equals(name, StringComparison.OrdinalIgnoreCase)) continue;
            if (found != null || equals < 0 || written != name) return null;
            found = parameter.Substring(equals + 1);
        }
        return found;
    }
}
