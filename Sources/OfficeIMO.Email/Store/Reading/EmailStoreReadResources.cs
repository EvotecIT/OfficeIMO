namespace OfficeIMO.Email.Store;

/// <summary>
/// Owns the temporary attachment files of a store session. They stay readable until the session closes. An operation that
/// finishes with each item before it reads the next one keeps the files of its current item apart from them.
/// </summary>
internal sealed class EmailStoreReadResources : IDisposable {
    private readonly EmailStoreReaderOptions _options;
    private readonly List<IDisposable> _resources = new List<IDisposable>();
    private long _attachmentBytes;
    private int _items;
    private readonly List<ItemStream> _streams = new List<ItemStream>();
    private ItemStream? _reading;
    private bool _disposed;

    internal EmailStoreReadResources(EmailStoreReaderOptions options) => _options = options;

    /// <summary>
    /// Decoded size of the source. Files of all its items fit into it, so only repeated reads, or items that share content,
    /// can keep more. Those stop at this size or at <see cref="EmailStoreReaderOptions.MaxTotalAttachmentBytes"/>,
    /// whichever is larger.
    /// </summary>
    internal long SourceBytes { get; set; }

    /// <summary>Keeps the files of one item until the session is disposed, or until the operation that reads it releases it.</summary>
    /// <param name="result">Item whose document lists all attachments.</param>
    /// <param name="additional">Owner of further files that attachments of the same document use.</param>
    /// <param name="document">Document that lists all attachments, when it is not the one of the result.</param>
    internal void Adopt(EmailReadResult result, EmailReadResult? additional = null, EmailDocument? document = null) {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailStore));
        if (!result.UsesFileBackedContent && additional?.UsesFileBackedContent != true) return;
        ItemStream? stream = _reading;
        if (stream == null && _items >= _options.MaxItems) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItems),
                _items + 1L, _options.MaxItems);
        }
        long itemBytes = EmailStoreAttachmentBudget.Measure(document ?? result.Document, _options.MaxTotalAttachmentBytes);
        long maximum = Math.Max(_options.MaxTotalAttachmentBytes, SourceBytes);
        // All files that exist now share the limit, whoever deletes them.
        long keptBytes = _attachmentBytes + _streams.Sum(static open => open.AttachmentBytes);
        if (itemBytes > maximum - keptBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
                keptBytes + itemBytes, maximum);
        }
        List<IDisposable> resources = stream?.Resources ?? _resources;
        foreach (IDisposable? resource in new[] { result.DetachResources(), additional?.DetachResources() }) {
            if (resource != null) resources.Add(resource);
        }
        if (stream != null) {
            stream.AttachmentBytes += itemBytes;
        } else {
            _items++;
            _attachmentBytes += itemBytes;
        }
    }

    /// <summary>Starts an operation that reads its items with <see cref="ReadStreamed"/>. Such operations can nest.</summary>
    internal IDisposable BeginItemStream() {
        var stream = new ItemStream(this);
        _streams.Add(stream);
        return stream;
    }

    /// <summary>
    /// Reads the next item of the innermost operation and deletes the files of its previous one. Every other read, such as
    /// one that a progress callback of the operation makes, keeps its files until the session closes.
    /// </summary>
    internal EmailStoreItem ReadStreamed(Func<EmailStoreItem> read) {
        if (_streams.Count == 0) return read();
        _reading = _streams[_streams.Count - 1];
        try {
            _reading.Release();
            return read();
        } finally { _reading = null; }
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        foreach (ItemStream stream in _streams) stream.Release();
        foreach (IDisposable resource in _resources) resource.Dispose();
        _resources.Clear();
    }

    /// <summary>The files of the item that one operation is working on.</summary>
    private sealed class ItemStream : IDisposable {
        private readonly EmailStoreReadResources _owner;

        internal ItemStream(EmailStoreReadResources owner) => _owner = owner;

        internal List<IDisposable> Resources { get; } = new List<IDisposable>();
        internal long AttachmentBytes { get; set; }

        internal void Release() {
            foreach (IDisposable resource in Resources) resource.Dispose();
            Resources.Clear();
            AttachmentBytes = 0;
        }

        public void Dispose() {
            Release();
            _owner._streams.Remove(this);
        }
    }
}
