namespace OfficeIMO.Email;

/// <summary>Resource limits for reading one MS-OXCFXICS message.</summary>
[PowerForge.Fluent.Fluent]
public sealed class FastTransferLoadOptions {
    /// <summary>Maximum bytes consumed, including markers and property metadata.</summary>
    public int MaxInputBytes { get; set; } = 128 * 1024 * 1024;

    /// <summary>Maximum size in bytes of an individual variable-length value or property name.</summary>
    public int MaxValueBytes { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum combined number of properties, recipients, and attachments, including embedded messages.</summary>
    public int MaxEntries { get; set; } = 100_000;

    /// <summary>Maximum combined number of elements in multi-valued properties.</summary>
    public int MaxMultiValueElements { get; set; } = 100_000;

    /// <summary>Maximum depth of embedded messages. Zero allows only the outer message.</summary>
    public int MaxNestedMessageDepth { get; set; } = 16;

    /// <summary>Transfer connection code page used for unlabelled String8 properties.</summary>
    public int String8CodePage { get; set; } = 1252;

    /// <summary>Receives the load report once for each load that succeeds, also when nothing was found.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal void Validate() {
        if (MaxInputBytes < 4) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes));
        if (MaxValueBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxValueBytes));
        if (MaxEntries < 1) throw new ArgumentOutOfRangeException(nameof(MaxEntries));
        if (MaxMultiValueElements < 1) throw new ArgumentOutOfRangeException(nameof(MaxMultiValueElements));
        if (MaxNestedMessageDepth is < 0 or > 64) throw new ArgumentOutOfRangeException(nameof(MaxNestedMessageDepth));
        if (String8CodePage < 1) throw new ArgumentOutOfRangeException(nameof(String8CodePage));
    }
}
