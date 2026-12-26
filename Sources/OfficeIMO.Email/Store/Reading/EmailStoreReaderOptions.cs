namespace OfficeIMO.Email.Store;

/// <summary>Safety and materialization limits for email-store readers.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreReaderOptions {
    private Encoding _pstPasswordEncoding = Encoding.ASCII;

    // Single-message EMLX loads use the caller's MIME policy during both indexing and materialization.
    internal EmailLoadOptions? EmlxMessageOptions { get; set; }
    internal EmailStoreReadResources? EmlxDocumentResources { get; set; }

    internal static EmailStoreReaderOptions Defaults { get; } = new EmailStoreReaderOptions();

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreReaderOptions Clone() {
        var copy = (EmailStoreReaderOptions)MemberwiseClone();
        if (PstPasswordEncoding is { IsReadOnly: false }) copy.PstPasswordEncoding = (System.Text.Encoding)PstPasswordEncoding.Clone();
        return copy;
    }

    /// <summary>
    /// Copies these options with different source-length, archive and (optionally) XML character bounds and every
    /// other limit unchanged.
    /// </summary>
    internal EmailStoreReaderOptions WithArchiveLimits(long maxInputBytes, long maxArchiveEntryBytes,
        long maxArchiveDecodedBytes, long? maxXmlCharactersPerItem = null) {
        EmailStoreReaderOptions copy = Clone();
        copy.MaxInputBytes = maxInputBytes;
        copy.MaxArchiveEntryBytes = maxArchiveEntryBytes;
        copy.MaxArchiveDecodedBytes = maxArchiveDecodedBytes;
        copy.MaxXmlCharactersPerItem = maxXmlCharactersPerItem ?? MaxXmlCharactersPerItem;
        return copy.Validated();
    }

    /// <summary>
    /// Logical file name of a stream source, such as <c>mailbox.pst</c> or <c>archive.olm</c>. Its extension selects the store
    /// format when the content alone cannot. Ignored when opening a path.
    /// </summary>
    public string? SourceName { get; set; }

    /// <summary>
    /// Convention of an mbox source. Detected for each message by default; set it when messages contain whole mailboxes, or
    /// quoted "From " lines that detection cannot tell apart.
    /// </summary>
    public MboxVariant MboxVariant { get; set; } = MboxVariant.Auto;

    /// <summary>Maximum seekable source length.</summary>
    public long MaxInputBytes { get; set; } = 1L * 1024 * 1024 * 1024 * 1024;
    /// <summary>
    /// Maximum index entries and blocks visited by one lookup or one pass over a tree of a PST, OST or DBX file. It is not
    /// used up by earlier reads, so a session can stay open for any number of items.
    /// </summary>
    public int MaxNodeCount { get; set; } = 25_000_000;
    /// <summary>Maximum tree traversal depth.</summary>
    public int MaxBTreeDepth { get; set; } = 32;
    /// <summary>Maximum PST/OST B-tree pages retained by the bounded random-access cache.</summary>
    internal int MaxCachedBTreePages { get; set; } = 512;
    /// <summary>Maximum folders materialized.</summary>
    public int MaxFolders { get; set; } = 100_000;
    /// <summary>
    /// Maximum items kept in memory together. Every format but PST and OST lists its items when it opens, so a store with
    /// more does not open. A PST or OST has an index of its own and is read item by item, so the limit applies only when
    /// a document reader loads the whole store at once, and one with more items can still be searched and exported.
    /// </summary>
    public int MaxItems { get; set; } = 1_000_000;
    /// <summary>Maximum MAPI properties decoded per item.</summary>
    public int MaxPropertiesPerItem { get; set; } = 16_384;
    /// <summary>Maximum decoded property bytes per item.</summary>
    public long MaxDecodedPropertyBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Maximum attachments per item.</summary>
    public int MaxAttachments { get; set; } = 10_000;
    /// <summary>Maximum decoded bytes in one attachment.</summary>
    public long MaxAttachmentBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>
    /// Maximum decoded attachment bytes that one call returns: those of one item and its nested messages for
    /// <see cref="EmailStore.ReadItem(EmailStoreItemReference, EmailStoreItemReadOptions, CancellationToken)"/>, and
    /// those of the whole store when a document reader loads it at once. Exports,
    /// conversions and merges read one item at a time, so the size of the store does not matter to them. It has the same
    /// meaning in every format. Except for a PST or OST, attachments read with
    /// <see cref="EmailStoreItemReadOptions.PreferStreamingAttachmentContent"/> stay in temporary files until the session
    /// closes. All of them together can take this limit or the decoded size of the source, whichever is larger, and belong
    /// to at most <see cref="MaxItems"/> items.
    /// </summary>
    public long MaxTotalAttachmentBytes { get; set; } = 4L * 1024 * 1024 * 1024;
    /// <summary>Whether a document reader that loads the whole store keeps attachment content in memory.</summary>
    public bool RetainAttachmentContent { get; set; } = true;
    /// <summary>Password to validate when PidTagPstPassword is nonzero. The value is never logged or retained by results.</summary>
    public string? PstPassword { get; set; }
    /// <summary>Byte encoding used for the legacy PST password checksum. Defaults to ASCII.</summary>
    public Encoding PstPasswordEncoding { get => _pstPasswordEncoding; set => _pstPasswordEncoding = value ?? Encoding.ASCII; }
    /// <summary>Whether a document reader also returns folder-associated information items.</summary>
    public bool IncludeAssociatedItems { get; set; }
    /// <summary>Whether a document reader also returns PST/OST items that no folder lists, recovered through their parent links.</summary>
    public bool IncludeOrphanedItems { get; set; }
    /// <summary>Maximum embedded-message recursion depth. Zero preserves the attachment without projecting its item.</summary>
    public int MaxNestedMessageDepth { get; set; } = 16;
    /// <summary>Maximum entries accepted from a compressed email-store archive.</summary>
    public int MaxArchiveEntries { get; set; } = 500_000;
    /// <summary>Maximum decoded size declared by one compressed archive entry.</summary>
    public long MaxArchiveEntryBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>
    /// Maximum total decoded size declared by all compressed archive entries. Recovery of a damaged OLM archive also limits it
    /// to 256 MB plus 100 times the size of the file.
    /// </summary>
    public long MaxArchiveDecodedBytes { get; set; } = 8L * 1024 * 1024 * 1024;
    /// <summary>Maximum XML characters parsed from one archive item. The property list of an EMLX file is limited to 4 MB.</summary>
    public long MaxXmlCharactersPerItem { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum RFC 5322/MIME message bytes accepted from one store item.</summary>
    public long MaxMessageBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum directory depth traversed by mailbox-directory sessions.</summary>
    public int MaxDirectoryDepth { get; set; } = 64;
    /// <summary>Maximum message and identified Apple attachment-storage files indexed by one mailbox-directory session.</summary>
    public int MaxDirectoryFileCount { get; set; } = 1_000_000;
    /// <summary>Maximum decoded bytes traversed from one PST/OST table data tree.</summary>
    public long MaxDecodedTableBytes { get; set; } = 8L * 1024 * 1024 * 1024;
    /// <summary>Maximum filesystem entries visited, including directories, sidecars and unrelated files.</summary>
    public int MaxDirectoryEntryCount { get; set; } = 2_000_000;

    internal EmailStoreReaderOptions Validated() {
        if (MboxVariant is < MboxVariant.Auto or > MboxVariant.Mboxcl2) throw new ArgumentOutOfRangeException(nameof(MboxVariant));
        Positive(MaxInputBytes, nameof(MaxInputBytes));
        Positive(MaxNodeCount, nameof(MaxNodeCount));
        Positive(MaxBTreeDepth, nameof(MaxBTreeDepth));
        Positive(MaxCachedBTreePages, nameof(MaxCachedBTreePages));
        Positive(MaxFolders, nameof(MaxFolders));
        Positive(MaxItems, nameof(MaxItems));
        Positive(MaxPropertiesPerItem, nameof(MaxPropertiesPerItem));
        Positive(MaxDecodedPropertyBytes, nameof(MaxDecodedPropertyBytes));
        Positive(MaxAttachments, nameof(MaxAttachments));
        Positive(MaxAttachmentBytes, nameof(MaxAttachmentBytes));
        Positive(MaxTotalAttachmentBytes, nameof(MaxTotalAttachmentBytes));
        Positive(MaxArchiveEntries, nameof(MaxArchiveEntries));
        Positive(MaxArchiveEntryBytes, nameof(MaxArchiveEntryBytes));
        Positive(MaxArchiveDecodedBytes, nameof(MaxArchiveDecodedBytes));
        Positive(MaxXmlCharactersPerItem, nameof(MaxXmlCharactersPerItem));
        Positive(MaxMessageBytes, nameof(MaxMessageBytes));
        Positive(MaxDirectoryDepth, nameof(MaxDirectoryDepth));
        Positive(MaxDirectoryFileCount, nameof(MaxDirectoryFileCount));
        Positive(MaxDecodedTableBytes, nameof(MaxDecodedTableBytes));
        Positive(MaxDirectoryEntryCount, nameof(MaxDirectoryEntryCount));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        return this;
    }

    private static void Positive(long value, string name) {
        if (value <= 0) throw new ArgumentOutOfRangeException(name);
    }
}
