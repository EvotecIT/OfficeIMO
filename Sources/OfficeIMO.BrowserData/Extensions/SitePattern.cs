namespace OfficeIMO.BrowserData;

/// <summary>A pattern such as "https://*.example.com/*", as browsers use it for the sites of an extension.</summary>
internal readonly struct SitePattern {
    private const string Everything = "<all_urls>", AnyPath = "/*";
    private const long MostPairs = 1_000_000;

    private SitePattern(string scheme, string host, string port, string path) => (Scheme, Host, Port, Path) = (scheme, host, port, path);

    private string Scheme { get; }
    private string Host { get; }
    private string Port { get; }
    private string Path { get; }

    internal bool IsForEveryHost => Host == "*" && Scheme is Everything or "*" or "http" or "https";

    internal static bool TryParse(string text, out SitePattern pattern) {
        pattern = new SitePattern(Everything, "*", "*", AnyPath);
        if (text == Everything) return true;
        int scheme = text.IndexOf("://", StringComparison.Ordinal);
        int path = scheme < 1 ? -1 : text.IndexOf('/', scheme + 3);
        if (path < 0) return false;
        string host = text.Substring(scheme + 3, path - scheme - 3).ToLowerInvariant(), port = "*";
        int colon = host.LastIndexOf(':');
        if (colon > host.LastIndexOf(']')) (host, port) = (host.Substring(0, colon), host.Substring(colon + 1));
        // A star stands only alone or for the names in front of a host.
        if (host != "*" && host.LastIndexOf('*') > 0 || host.StartsWith("*", StringComparison.Ordinal) && host != "*" && !host.StartsWith("*.", StringComparison.Ordinal)) return false;
        pattern = new SitePattern(text.Substring(0, scheme).ToLowerInvariant(), host, port, text.Substring(path));
        return true;
    }

    /// <summary>
    /// The sites that are in both lists, which is how a browser applies the user's choice to what an extension asked for.
    /// </summary>
    /// <param name="asked">What the extension has.</param>
    /// <param name="granted">What the user left. It can be wider than what the extension asked for.</param>
    /// <param name="isComplete">Set to false when a pattern isn't clear, so that it is missing.</param>
    internal static IReadOnlyList<string> Common(IReadOnlyList<string> asked, IReadOnlyList<string> granted, ref bool isComplete) {
        var common = new List<string>();
        var known = new HashSet<string>(StringComparer.Ordinal);
        var same = new HashSet<string>(granted, StringComparer.Ordinal);
        foreach (string site in asked) if (same.Contains(site) && known.Add(site)) common.Add(site);
        if ((long)asked.Count * granted.Count > MostPairs) {
            isComplete = false;
            return common;
        }
        var others = new List<SitePattern>();
        foreach (string site in granted) {
            if (TryParse(site, out SitePattern pattern)) others.Add(pattern);
            else isComplete &= known.Contains(site);
        }
        foreach (string site in asked) {
            if (known.Contains(site)) continue;
            if (!TryParse(site, out SitePattern pattern)) {
                isComplete &= granted.Count == 0;
                continue;
            }
            foreach (SitePattern other in others) if (pattern.And(other, ref isComplete) is { } both && known.Add(both)) common.Add(both);
        }
        return common;
    }

    private string? And(SitePattern other, ref bool isComplete) {
        string? scheme = Narrower(Scheme, other.Scheme, static (wide, narrow) => wide == Everything || wide == "*" && narrow is "http" or "https");
        string? host = Narrower(Host, other.Host, static (wide, narrow) => wide == "*"
            || wide.StartsWith("*.", StringComparison.Ordinal) && (narrow == wide.Substring(2) || narrow.EndsWith(wide.Substring(1), StringComparison.Ordinal)));
        string? port = Narrower(Port, other.Port, static (wide, _) => wide == "*");
        if (scheme == null || host == null || port == null) return null;
        string? path = Narrower(Path, other.Path, static (wide, _) => wide == AnyPath);
        if (path == null) {
            // Both name certain pages. Whether these overlap isn't worked out.
            isComplete = false;
            return null;
        }
        return scheme == Everything ? Everything : scheme + "://" + host + (port == "*" ? string.Empty : ":" + port) + path;
    }

    private static string? Narrower(string first, string second, Func<string, string, bool> covers) =>
        first == second || covers(second, first) ? first : covers(first, second) ? second : null;
}
