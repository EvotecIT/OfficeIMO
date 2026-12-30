using OfficeIMO.Email.Store;

namespace OfficeIMO.Reader.Email;

/// <summary>Options for projecting email stores through OfficeIMO.Reader.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderEmailStoreOptions {
    /// <summary>Controls concealed HTML in derived item content. Selected bodies are inspected under either policy.</summary>
    public OfficeIMO.Email.EmailConcealedTextPolicy ConcealedTextPolicy { get; set; }
    private const int DefaultMaxItems = 25_000;
    private int? _maxItems;

    /// <summary>
    /// Gets or sets bounded store-reader options. Registrations capture a defensive copy.
    /// A Reader-level <see cref="ReaderOptions.MaxInputBytes"/> can narrow, but never widen, this limit.
    /// </summary>
    /// <remarks>
    /// A configured PST password is retained by the handler registration in memory so subsequent reads can use it.
    /// It is never added to Reader results, diagnostics, or metadata.
    /// </remarks>
    public EmailStoreReaderOptions? StoreOptions { get; set; }

    /// <summary>
    /// Optional query that selects the items to project. This is the preferred way to ingest
    /// a narrow slice of a very large PST or OST. Items are read in store order, so its Sort must be empty.
    /// </summary>
    public EmailStoreQuery? Query { get; set; }

    /// <summary>
    /// Selective item parts projected before Reader chunking. Null uses the full semantic item profile.
    /// </summary>
    public EmailStoreItemReadOptions? ItemReadOptions { get; set; }

    /// <summary>
    /// Whether store attachment payloads use session-bound streams instead of resident byte arrays.
    /// Enabled by default for bounded large-store ingestion.
    /// </summary>
    /// <remarks>
    /// Streamed attachments expose metadata in Reader assets; supported text is projected while the session is open.
    /// Set this to false to request resident asset payloads. An explicit streaming item-read preference still applies.
    /// </remarks>
    public bool StreamAttachmentContent { get; set; } = true;

    /// <summary>
    /// Maximum matching items read from one store. A Reader result holds all its items in memory, so it stops at 25,000 by
    /// default and says so in a limit diagnostic. Enumerating the store's items one at a time has no default limit; set a
    /// value to end that enumeration early.
    /// </summary>
    public int MaxItems {
        get => _maxItems ?? DefaultMaxItems;
        set {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value);
            _maxItems = value;
        }
    }

    // Items handed over one at a time are not kept, so only a limit the caller chose ends that read.
    internal int MaxStreamedItems => _maxItems ?? int.MaxValue;

    internal ReaderEmailStoreOptions WithMaxItemsOf(ReaderEmailStoreOptions? source) {
        _maxItems = source?._maxItems;
        return this;
    }

    /// <summary>
    /// Whether a corrupt or over-limit item is diagnosed and skipped instead of aborting the store. With a query, this
    /// includes items whose summary cannot be read to test them against it.
    /// </summary>
    public bool ContinueOnItemError { get; set; } = true;

    /// <summary>
    /// Whether Reader hashes the complete source store. Disabled by default because hashing a huge PST/OST forces a
    /// full sequential read even when parsing selected items is random-access and bounded. Chunk hashes still follow
    /// <see cref="ReaderOptions.ComputeHashes"/>.
    /// </summary>
    public bool ComputeSourceHash { get; set; }
}
