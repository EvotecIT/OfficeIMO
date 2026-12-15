namespace OfficeIMO.Html;

/// <summary>Input limits and deterministic HTML entry selection for a ZIP site bundle.</summary>
[PowerForge.Fluent.Fluent]
public sealed class HtmlSiteBundleOptions {
    /// <summary>Optional exact, case-sensitive HTML entry path. When absent, root index.html,
    /// then root index.htm, then a single HTML entry is selected; ambiguous bundles are rejected.</summary>
    public string? EntryPath { get; set; }

    /// <summary>Virtual root URI for archive paths. It must be an absolute HTTP(S) directory URI
    /// without credentials, query or fragment. It does not authorize network access.</summary>
    public Uri ArchiveBaseUri { get; set; } = new Uri("https://bundle.officeimo.invalid/");

    /// <summary>Maximum encoded input ZIP bytes.</summary>
    public long MaxArchiveBytes { get; set; } = 64L * 1024L * 1024L;
    /// <summary>Maximum ZIP entries, including directory entries, checked before ZIP metadata is materialized.</summary>
    public int MaxEntryCount { get; set; } = 2048;
    /// <summary>Maximum decoded bytes of any single entry.</summary>
    public long MaxEntryBytes { get; set; } = 16L * 1024L * 1024L;
    /// <summary>Maximum combined decoded bytes of all entries, including unused resources.</summary>
    public long MaxTotalDecodedBytes { get; set; } = 128L * 1024L * 1024L;
    /// <summary>Maximum declared expansion ratio for any nonempty entry.</summary>
    public double MaxCompressionRatio { get; set; } = 200D;

    private HtmlLoadOptions _htmlOptions = new HtmlLoadOptions();

    /// <summary>Parser, trust and URL settings for the selected HTML entry. The archive base URI and resources are applied on top.</summary>
    public HtmlLoadOptions HtmlOptions {
        get => _htmlOptions;
        set => _htmlOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    internal HtmlSiteBundleOptions Snapshot() {
        if (MaxArchiveBytes < 1 || MaxArchiveBytes > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(MaxArchiveBytes));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxEntryCount, 1);
        if (MaxEntryBytes < 1 || MaxEntryBytes > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(MaxEntryBytes));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalDecodedBytes, 1);
        if (MaxCompressionRatio < 1D || double.IsInfinity(MaxCompressionRatio) || double.IsNaN(MaxCompressionRatio))
            throw new ArgumentOutOfRangeException(nameof(MaxCompressionRatio));
        if (ArchiveBaseUri == null || !ArchiveBaseUri.IsAbsoluteUri
            || (ArchiveBaseUri.Scheme != Uri.UriSchemeHttps && ArchiveBaseUri.Scheme != Uri.UriSchemeHttp)
            || ArchiveBaseUri.UserInfo.Length != 0 || ArchiveBaseUri.Query.Length != 0 || ArchiveBaseUri.Fragment.Length != 0
            || !ArchiveBaseUri.AbsolutePath.EndsWith("/", StringComparison.Ordinal)) {
            throw new ArgumentException("The archive base URI must be an absolute HTTP(S) directory URI without credentials, query or fragment.", nameof(ArchiveBaseUri));
        }
        return new HtmlSiteBundleOptions {
            EntryPath = EntryPath,
            ArchiveBaseUri = ArchiveBaseUri,
            MaxArchiveBytes = MaxArchiveBytes,
            MaxEntryCount = MaxEntryCount,
            MaxEntryBytes = MaxEntryBytes,
            MaxTotalDecodedBytes = MaxTotalDecodedBytes,
            MaxCompressionRatio = MaxCompressionRatio,
            HtmlOptions = HtmlOptions.Clone()
        };
    }
}
