namespace OfficeIMO.Email.Store;

/// <summary>Bounds and owns temporary attachment content for the lifetime of one store session.</summary>
internal sealed class EmailStoreReadResources : IDisposable {
    private readonly EmailStoreReaderOptions _options;
    private readonly List<IDisposable> _resources = new List<IDisposable>();
    private long _attachmentBytes;
    private int _items;
    private bool _disposed;

    internal EmailStoreReadResources(EmailStoreReaderOptions options) => _options = options;

    /// <summary>Keeps the files of one item until the session is disposed.</summary>
    /// <param name="result">Item whose document lists all attachments.</param>
    /// <param name="additional">Owner of further files that attachments of the same document use.</param>
    internal void Adopt(EmailReadResult result, EmailReadResult? additional = null) {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailStoreSession));
        if (!result.UsesFileBackedContent && additional?.UsesFileBackedContent != true) return;
        if (_items >= _options.MaxItemCount) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItemCount),
                _items + 1L, _options.MaxItemCount);
        }
        long total = EmailStoreAttachmentBudget.AddDocument(result.Document, _attachmentBytes, _options.MaxTotalAttachmentBytes);
        foreach (IDisposable? resource in new[] { result.DetachResources(), additional?.DetachResources() }) {
            if (resource != null) _resources.Add(resource);
        }
        _items++;
        _attachmentBytes = total;
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        foreach (IDisposable resource in _resources) resource.Dispose();
        _resources.Clear();
    }
}
