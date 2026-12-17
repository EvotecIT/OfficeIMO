namespace OfficeIMO;

/// <summary>
/// Controls bounded HTTP and HTTPS retrieval of remote content, such as images referenced by a document.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeRemoteLoadOptions {
    /// <summary>Default maximum response size: 10 MiB.</summary>
    public static long DefaultMaxResponseBytes => 10L * 1024L * 1024L;

    /// <summary>Default user agent sent when <see cref="Headers"/> has no User-Agent entry.</summary>
    public static string DefaultUserAgent => "OfficeIMO";

    /// <summary>Maximum response size in bytes. Default: 10 MiB.</summary>
    public long MaxResponseBytes { get; set; } = DefaultMaxResponseBytes;

    /// <summary>Maximum time allowed for the complete request, including reading the response. Default: 30 seconds.</summary>
    public TimeSpan Timeout { get; set; } = TimeSpan.FromSeconds(30);

    /// <summary>Maximum number of same-origin redirects that may be followed. Default: 5.</summary>
    public int MaxRedirects { get; set; } = 5;

    /// <summary>
    /// Allows loopback, private, link-local, multicast, and otherwise non-public destination
    /// addresses. The secure default is <c>false</c>; enable this only for explicitly trusted
    /// intranet sources.
    /// </summary>
    public bool AllowPrivateNetworkAddresses { get; set; }

    /// <summary>
    /// Optional exact host allowlist. When non-empty, every initial and redirected destination
    /// must match one of these host names (case-insensitive). Entries are host names only.
    /// </summary>
    public ISet<string> AllowedHosts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Headers sent with every request, including redirected ones. Names are case-insensitive.</summary>
    public IDictionary<string, string> Headers { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// User agent sent when <see cref="Headers"/> has no User-Agent entry. Default: <c>OfficeIMO</c>.
    /// <see langword="null"/> sends no user agent.
    /// </summary>
    public string? UserAgent { get; set; } = DefaultUserAgent;

    /// <summary>
    /// Optional media-type allowlist, such as <c>image/png</c>. When non-empty, the response must declare one of these
    /// types (case-insensitive). The consuming operation may restrict the accepted types further.
    /// </summary>
    public ISet<string> AllowedContentTypes { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    internal OfficeRemoteLoadOptions Copy() {
        var copy = new OfficeRemoteLoadOptions {
            MaxResponseBytes = MaxResponseBytes, Timeout = Timeout, MaxRedirects = MaxRedirects,
            AllowPrivateNetworkAddresses = AllowPrivateNetworkAddresses, UserAgent = UserAgent
        };
        foreach (string host in AllowedHosts) copy.AllowedHosts.Add(host);
        foreach (KeyValuePair<string, string> header in Headers) copy.Headers[header.Key] = header.Value;
        foreach (string contentType in AllowedContentTypes) copy.AllowedContentTypes.Add(contentType);
        return copy;
    }

    internal Snapshot CreateSnapshot() {
        if (MaxResponseBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxResponseBytes), "MaxResponseBytes must be greater than zero.");
        }

        if (Timeout <= TimeSpan.Zero && Timeout != System.Threading.Timeout.InfiniteTimeSpan) {
            throw new ArgumentOutOfRangeException(nameof(Timeout), "Timeout must be positive or infinite.");
        }

        if (MaxRedirects < 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxRedirects), "MaxRedirects cannot be negative.");
        }

        var allowedHosts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string host in AllowedHosts) {
            if (string.IsNullOrWhiteSpace(host)) {
                throw new ArgumentException("AllowedHosts cannot contain an empty host name.", nameof(AllowedHosts));
            }
            allowedHosts.Add(host.Trim().TrimEnd('.'));
        }

        var headers = new List<KeyValuePair<string, string>>(Headers.Count);
        foreach (KeyValuePair<string, string> header in Headers) {
            if (string.IsNullOrWhiteSpace(header.Key)) {
                throw new ArgumentException("Headers cannot contain an empty header name.", nameof(Headers));
            }
            if (header.Value == null) {
                throw new ArgumentException("Header '" + header.Key + "' has no value.", nameof(Headers));
            }
            headers.Add(new KeyValuePair<string, string>(header.Key.Trim(), header.Value));
        }

        if (UserAgent != null && UserAgent.Trim().Length == 0) {
            throw new ArgumentException("UserAgent cannot be empty; set it to null to send no user agent.", nameof(UserAgent));
        }

        var allowedContentTypes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string contentType in AllowedContentTypes) {
            if (string.IsNullOrWhiteSpace(contentType)) {
                throw new ArgumentException("AllowedContentTypes cannot contain an empty media type.", nameof(AllowedContentTypes));
            }
            allowedContentTypes.Add(contentType.Trim());
        }

        return new Snapshot(MaxResponseBytes, Timeout, MaxRedirects, AllowPrivateNetworkAddresses, allowedHosts, headers,
            UserAgent?.Trim(), allowedContentTypes);
    }

    internal sealed class Snapshot {
        internal Snapshot(long maxResponseBytes, TimeSpan timeout, int maxRedirects, bool allowPrivateNetworkAddresses,
            HashSet<string> allowedHosts, IReadOnlyList<KeyValuePair<string, string>> headers, string? userAgent,
            HashSet<string> allowedContentTypes) {
            MaxResponseBytes = maxResponseBytes;
            Timeout = timeout;
            MaxRedirects = maxRedirects;
            AllowPrivateNetworkAddresses = allowPrivateNetworkAddresses;
            AllowedHosts = allowedHosts;
            Headers = headers;
            UserAgent = userAgent;
            AllowedContentTypes = allowedContentTypes;
        }

        internal long MaxResponseBytes { get; }
        internal TimeSpan Timeout { get; }
        internal int MaxRedirects { get; }
        internal bool AllowPrivateNetworkAddresses { get; }
        internal HashSet<string> AllowedHosts { get; }
        internal IReadOnlyList<KeyValuePair<string, string>> Headers { get; }
        internal string? UserAgent { get; }
        internal HashSet<string> AllowedContentTypes { get; }
    }
}
