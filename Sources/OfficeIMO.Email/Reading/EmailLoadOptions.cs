namespace OfficeIMO.Email;

/// <summary>Resource limits, content storage and preservation settings for loading one email artifact.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailLoadOptions {
    internal static EmailLoadOptions Defaults { get; } = new EmailLoadOptions();

    /// <summary>Maximum artifact size accepted. Defaults to 256 MiB.</summary>
    public long MaxInputBytes { get; set; } = 256L * 1024L * 1024L;
    /// <summary>Maximum bytes allowed in one MIME header section.</summary>
    public int MaxHeaderBytes { get; set; } = 1024 * 1024;
    /// <summary>Maximum number of header fields in one entity.</summary>
    public int MaxHeaders { get; set; } = 10000;
    /// <summary>Maximum MIME entity count.</summary>
    public int MaxParts { get; set; } = 10000;
    /// <summary>Maximum nested MIME depth.</summary>
    public int MaxMimeDepth { get; set; } = 64;
    /// <summary>Maximum decoded bytes for one attachment.</summary>
    public long MaxAttachmentBytes { get; set; } = 128L * 1024L * 1024L;
    /// <summary>Maximum aggregate decoded attachment bytes.</summary>
    public long MaxTotalAttachmentBytes { get; set; } = 512L * 1024L * 1024L;
    /// <summary>Maximum embedded-message recursion depth.</summary>
    public int MaxNestedMessageDepth { get; set; } = 16;
    /// <summary>Whether decoded attachment content is retained.</summary>
    public bool IncludeAttachmentContent { get; set; } = true;
    /// <summary>Whether embedded messages are parsed into nested documents. Attachment metadata remains available.</summary>
    public bool IncludeEmbeddedMessages { get; set; } = true;
    /// <summary>Whether original artifact bytes are retained for explicit lossless writing.</summary>
    public bool PreserveRawSource { get; set; }
    /// <summary>Maximum CFB directory entries accepted while reading MSG.</summary>
    public int MaxCompoundDirectoryEntries { get; set; } = 65536;
    /// <summary>Maximum aggregate MAPI properties across an artifact and embedded messages.</summary>
    public int MaxMapiProperties { get; set; } = 100000;
    /// <summary>Maximum aggregate decoded MSG/TNEF property bytes and MIME body/semantic-part bytes, checked before materialization.</summary>
    public long MaxDecodedPropertyBytes { get; set; } = 512L * 1024L * 1024L;
    /// <summary>Maximum number of TNEF attributes.</summary>
    public int MaxTnefAttributes { get; set; } = 100000;
    /// <summary>Maximum aggregate attachment count across the message and nested messages.</summary>
    public int MaxAttachments { get; set; } = 10000;

    /// <summary>
    /// Logical file name of a stream or in-memory source, such as <c>template.oft</c>. Its extension tells formats that share a
    /// signature apart (an Outlook template from an Outlook message). Ignored when loading from a path.
    /// </summary>
    public string? SourceName { get; set; }

    /// <summary>
    /// Where retained attachment payloads live. <see cref="EmailReadContentStorage.TemporaryFiles"/> keeps them in temporary
    /// files owned by the loaded document; dispose the document to delete them. Defaults to memory.
    /// </summary>
    public EmailReadContentStorage ContentStorage { get; set; } = EmailReadContentStorage.Memory;

    /// <summary>The message is read from a store that keeps its original bytes or never had them, so their absence is not a finding.</summary>
    internal bool SourceStaysInStore { get; set; }

    /// <summary>The most MIME and message levels in total. <see cref="MaxMimeDepth"/> starts again inside every embedded message.</summary>
    internal int MaxTotalMimeLevels { get; set; } = int.MaxValue;

    /// <summary>
    /// Receives the load report: the reader's findings and the number of bytes read. It runs once for each load, also when
    /// nothing was found, and before a load that failed throws.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public EmailLoadOptions Clone() => (EmailLoadOptions)MemberwiseClone();

    internal EmailLoadOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxHeaderBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxHeaders);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxParts);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMimeDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxCompoundDirectoryEntries);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMapiProperties);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTnefAttributes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachments);
        if (ContentStorage is not (EmailReadContentStorage.Memory or EmailReadContentStorage.TemporaryFiles))
            throw new ArgumentOutOfRangeException(nameof(ContentStorage));
        return this;
    }
}
