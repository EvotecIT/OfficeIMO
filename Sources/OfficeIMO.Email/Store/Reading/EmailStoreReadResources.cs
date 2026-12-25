namespace OfficeIMO.Email.Store;

/// <summary>
/// Owns the temporary attachment files of a store session. They stay readable until the session closes, except in operations
/// that release each item before they read the next one.
/// </summary>
internal sealed class EmailStoreReadResources : IDisposable {
    private readonly EmailStoreReaderOptions _options;
    private readonly List<IDisposable> _resources = new List<IDisposable>();
    private long _attachmentBytes;
    private int _items;
    private int _releaseScopes;
    private int _retainedResources;
    private int _retainedItems;
    private long _retainedBytes;
    private bool _disposed;

    internal EmailStoreReadResources(EmailStoreReaderOptions options) => _options = options;

    /// <summary>
    /// Decoded size of the source. Files of all its items fit into it, so only repeated reads, or items that share content,
    /// can keep more. Those stop at this size or at <see cref="EmailStoreReaderOptions.MaxTotalAttachmentBytes"/>,
    /// whichever is larger.
    /// </summary>
    internal long SourceBytes { get; set; }

    /// <summary>Keeps the files of one item until the session is disposed or the item is released.</summary>
    /// <param name="result">Item whose document lists all attachments.</param>
    /// <param name="additional">Owner of further files that attachments of the same document use.</param>
    internal void Adopt(EmailReadResult result, EmailReadResult? additional = null) {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailStoreSession));
        if (!result.UsesFileBackedContent && additional?.UsesFileBackedContent != true) return;
        if (_items >= _options.MaxItemCount) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItemCount),
                _items + 1L, _options.MaxItemCount);
        }
        long itemBytes = EmailStoreAttachmentBudget.Measure(result.Document, _options.MaxTotalAttachmentBytes);
        long maximum = Math.Max(_options.MaxTotalAttachmentBytes, SourceBytes);
        if (itemBytes > maximum - _attachmentBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
                _attachmentBytes + itemBytes, maximum);
        }
        foreach (IDisposable? resource in new[] { result.DetachResources(), additional?.DetachResources() }) {
            if (resource != null) _resources.Add(resource);
        }
        _items++;
        _attachmentBytes += itemBytes;
    }

    /// <summary>Starts a scope whose items are released one by one. Files kept before it stay available.</summary>
    internal IDisposable BeginItemRelease() {
        if (_releaseScopes++ == 0) {
            _retainedResources = _resources.Count;
            _retainedItems = _items;
            _retainedBytes = _attachmentBytes;
        }
        return new ReleaseScope(this);
    }

    /// <summary>Deletes the files of the previous item of a release scope. Does nothing outside of one.</summary>
    internal void ReleasePreviousItem() {
        if (_releaseScopes == 0 || _disposed) return;
        for (int index = _resources.Count - 1; index >= _retainedResources; index--) {
            IDisposable resource = _resources[index];
            _resources.RemoveAt(index);
            resource.Dispose();
        }
        _items = _retainedItems;
        _attachmentBytes = _retainedBytes;
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        foreach (IDisposable resource in _resources) resource.Dispose();
        _resources.Clear();
    }

    private sealed class ReleaseScope : IDisposable {
        private EmailStoreReadResources? _owner;

        internal ReleaseScope(EmailStoreReadResources owner) => _owner = owner;

        public void Dispose() {
            if (_owner == null) return;
            _owner.ReleasePreviousItem();
            _owner._releaseScopes--;
            _owner = null;
        }
    }
}
