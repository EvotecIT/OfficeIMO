namespace OfficeIMO.Xps;

/// <summary>Options applied when loading XPS and OpenXPS packages. The defaults are bounded for untrusted input.</summary>
[PowerForge.Fluent.Fluent]
public sealed class XpsLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum compressed input bytes (default 128 MiB). Must be positive.</summary>
    public long MaxInputBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Resource budgets applied before materializing package parts and page XML.</summary>
    public XpsReadLimits Limits { get; set; } = new XpsReadLimits();
    /// <summary>Returns an independent, validated copy of these options.</summary>
    public XpsLoadOptions Clone() => new XpsLoadOptions { OnReport = OnReport, MaxInputBytes = SnapshotMaxInputBytes(), Limits = SnapshotLimits() };
    internal XpsReadLimits SnapshotLimits() => (Limits ?? throw new ArgumentNullException(nameof(Limits))).Snapshot();
    internal long SnapshotMaxInputBytes() => MaxInputBytes > 0 ? MaxInputBytes
        : throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), "The XPS input limit must be positive.");
}

/// <summary>Resource budgets applied while reading an XPS package, after the input size check. Every limit must be positive.</summary>
[PowerForge.Fluent.Fluent]
public sealed class XpsReadLimits {
    /// <summary>Maximum expanded bytes across all parts (default 256 MiB).</summary>
    public long MaxExpandedBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum expanded bytes for one part (default 32 MiB).</summary>
    public int MaxPartBytes { get; set; } = 32 * 1024 * 1024;
    /// <summary>Maximum ZIP entries (default 10,000).</summary>
    public int MaxParts { get; set; } = 10000;
    /// <summary>Maximum page references across the document sequence (default 5,000).</summary>
    public int MaxPages { get; set; } = 5000;
    /// <summary>Maximum XML element nesting depth (default 64).</summary>
    public int MaxDepth { get; set; } = 64;
    internal XpsReadLimits Snapshot() {
        if (MaxExpandedBytes <= 0 || MaxPartBytes <= 0 ||
            MaxParts <= 0 || MaxPages <= 0 || MaxDepth <= 0)
            throw new ArgumentOutOfRangeException(nameof(XpsReadLimits), "All XPS limits must be positive.");
        return (XpsReadLimits)MemberwiseClone();
    }
}

/// <summary>Options applied when creating an XPS document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class XpsCreateOptions {
    /// <summary>The fixed-page markup dialect of the new document. Default: <see cref="XpsFormat.OpenXps"/>.</summary>
    public XpsFormat Format { get; set; } = XpsFormat.OpenXps;
}

/// <summary>The native fixed-page markup dialect, independent of the filename extension.</summary>
public enum XpsFormat {
    /// <summary>Microsoft XML Paper Specification 1.0.</summary>
    Xps,
    /// <summary>ECMA-388 OpenXPS.</summary>
    OpenXps
}
