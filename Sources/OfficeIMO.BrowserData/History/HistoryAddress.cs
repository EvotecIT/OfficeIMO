using System.Text.RegularExpressions;

namespace OfficeIMO.BrowserData;

/// <summary>Takes addresses apart without interpreting them further, because history holds whatever pages made up.</summary>
internal static class HistoryAddress {
    /// <summary>The host in lowercase, or an empty text for an address without one.</summary>
    internal static string Host(string url) {
        if (!Authority(url, out int start, out int end)) return string.Empty;
        string host = url.Substring(start, end - start);
        host = host.Substring(host.LastIndexOf('@') + 1);
        int port = host.LastIndexOf(':');
        // The colons of an IPv6 address are inside brackets.
        if (port > host.LastIndexOf(']')) host = host.Substring(0, port);
        return host.TrimEnd('.').ToLowerInvariant();
    }

    /// <summary>The address without a user name, a password, a query string and a fragment.</summary>
    internal static string WithoutQuery(string url) {
        int end = url.IndexOfAny(new[] { '?', '#' });
        if (end >= 0) url = url.Substring(0, end);
        // Also in an address inside another one, as after "view-source:". An "@" in a path stays.
        return Regex.Replace(url, @"(?<=://)[^/\\]*@", string.Empty, RegexOptions.CultureInvariant);
    }

    private static bool Authority(string url, out int start, out int end) {
        (start, end) = (0, 0);
        string? scheme = BookmarkText.Scheme(url);
        if (scheme == null || string.CompareOrdinal(url, scheme.Length, "://", 0, 3) != 0) return false;
        start = scheme.Length + 3;
        end = url.IndexOfAny(new[] { '/', '?', '#', '\\' }, start);
        if (end < 0) end = url.Length;
        return end > start;
    }

    /// <summary>The form browsers store a host in, for a filter.</summary>
    internal static string FilterHost(string host) {
        string name = (host ?? throw new ArgumentException("A host is null.", nameof(BrowserHistoryLoadOptions.Hosts))).Trim().Trim('.');
        if (name.Length == 0 || name.IndexOfAny(new[] { '/', '?', '#', '@', '*', ' ' }) >= 0)
            throw new ArgumentException($"'{host}' isn't a host name. Use a form like example.com.", nameof(BrowserHistoryLoadOptions.Hosts));
        if (name.All(static character => character < 128)) return name.ToLowerInvariant();
        try {
            return new IdnMapping().GetAscii(name).ToLowerInvariant();
        } catch (ArgumentException exception) {
            throw new ArgumentException($"'{host}' isn't a host name. Use a form like example.com.", nameof(BrowserHistoryLoadOptions.Hosts), exception);
        }
    }

    internal static bool Matches(string host, IList<string> filters) =>
        filters.Count == 0 || filters.Any(filter => host == filter || host.Length > filter.Length && host[host.Length - filter.Length - 1] == '.' && host.EndsWith(filter, StringComparison.Ordinal));
}
