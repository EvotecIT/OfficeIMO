using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Controls bounded HTTP and HTTPS image retrieval.
/// </summary>
public sealed class OfficeRemoteImageLoadOptions {
    /// <summary>Default maximum response size: 10 MiB.</summary>
    public static long DefaultMaxBytes => 10L * 1024L * 1024L;

    /// <summary>Maximum response size in bytes.</summary>
    public long MaxBytes { get; set; } = DefaultMaxBytes;

    /// <summary>Maximum time allowed for the complete request.</summary>
    public TimeSpan Timeout { get; set; } = TimeSpan.FromSeconds(30);

    /// <summary>Maximum number of same-origin redirects that may be followed.</summary>
    public int MaxRedirects { get; set; } = 5;

    /// <summary>
    /// Allows loopback, private, link-local, multicast, and otherwise non-public destination
    /// addresses. The secure default is <c>false</c>; enable this only for explicitly trusted
    /// intranet image sources.
    /// </summary>
    public bool AllowPrivateNetworkAddresses { get; set; }

    /// <summary>
    /// Optional exact host allowlist. When non-empty, every initial and redirected destination
    /// must match one of these host names (case-insensitive).
    /// </summary>
    public ISet<string> AllowedHosts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    internal OfficeRemoteImageLoadOptions Copy() {
        var copy = new OfficeRemoteImageLoadOptions {
            MaxBytes = MaxBytes, Timeout = Timeout, MaxRedirects = MaxRedirects,
            AllowPrivateNetworkAddresses = AllowPrivateNetworkAddresses
        };
        foreach (string host in AllowedHosts) copy.AllowedHosts.Add(host);
        return copy;
    }

    internal Snapshot CreateSnapshot() {
        if (MaxBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxBytes), "MaxBytes must be greater than zero.");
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

        return new Snapshot(MaxBytes, Timeout, MaxRedirects, AllowPrivateNetworkAddresses, allowedHosts);
    }

    internal sealed class Snapshot {
        internal Snapshot(long maximumBytes, TimeSpan timeout, int maximumRedirects, bool allowPrivateNetworkAddresses, HashSet<string> allowedHosts) {
            MaxBytes = maximumBytes;
            Timeout = timeout;
            MaxRedirects = maximumRedirects;
            AllowPrivateNetworkAddresses = allowPrivateNetworkAddresses;
            AllowedHosts = allowedHosts;
        }

        internal long MaxBytes { get; }
        internal TimeSpan Timeout { get; }
        internal int MaxRedirects { get; }
        internal bool AllowPrivateNetworkAddresses { get; }
        internal HashSet<string> AllowedHosts { get; }
    }
}
