namespace OfficeIMO.Email.Store;

internal sealed class PstStoreSessionBackend : IEmailStoreSessionBackend {
    private readonly EmailStoreSessionLifetime _lifetime = new EmailStoreSessionLifetime();
    private readonly PstStoreReader _reader;

    internal PstStoreSessionBackend(Stream stream, EmailStoreFormat format,
        EmailStoreReaderOptions options, CancellationToken cancellationToken) {
        _reader = new PstStoreReader(options, _lifetime);
        Guard(() => _reader.Open(stream, format, loadCompleteIndexes: false, cancellationToken));
    }

    public EmailStoreFormat Format => _reader.Format;
    public string? DisplayName => _reader.DisplayName;
    public long SourceLength => _reader.SourceLength;
    public IReadOnlyList<EmailStoreFolderInfo> Folders => _reader.Folders;
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => _reader.Diagnostics;
    internal bool IsPasswordProtected => _reader.IsPasswordProtected;
    internal bool IsOfficeImoWriterStore => _reader.IsOfficeImoWriterStore;

    public IEnumerable<EmailStoreItemReference> EnumerateItems(
        EmailStoreEnumerationOptions options, CancellationToken cancellationToken) =>
        Guard(_reader.EnumerateItemReferences(options, cancellationToken));

    internal void SetMailboxMigrationFolders(IEnumerable<EmailStoreFolderId> folders, CancellationToken cancellationToken) =>
        _reader.SetMailboxMigrationFolders(folders, cancellationToken);

    /// <summary>Requires the folder contents tables written by the managed PST writer.</summary>
    internal IEnumerable<EmailStoreItemReference> EnumerateVerificationItems(
        EmailStoreEnumerationOptions options, CancellationToken cancellationToken) =>
        Guard(_reader.EnumerateItemReferences(options, cancellationToken, requireIndexedContents: true));

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
        CancellationToken cancellationToken) =>
        Guard(() => _reader.ReadReferencedSummary(reference, cancellationToken));

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) =>
        Guard(() => _reader.ReadReferencedItem(reference, options, cancellationToken));

    internal EmailStoreStructuralValidationResult ValidateStructure(
        EmailStoreValidationOptions options, CancellationToken cancellationToken) =>
        Guard(() => _reader.ValidateStructure(options, cancellationToken));

    public void Dispose() => _lifetime.Dispose();

    // The NDB reader validates sizes and offsets with checked arithmetic; an overflow means a corrupt store.
    private static InvalidDataException Corrupt(OverflowException exception) =>
        new InvalidDataException("The PST/OST file declares a size or offset outside the supported range.", exception);

    private static void Guard(Action action) {
        try { action(); } catch (OverflowException exception) { throw Corrupt(exception); }
    }

    private static T Guard<T>(Func<T> read) {
        try { return read(); } catch (OverflowException exception) { throw Corrupt(exception); }
    }

    private static IEnumerable<T> Guard<T>(IEnumerable<T> source) {
        using IEnumerator<T> enumerator = source.GetEnumerator();
        while (true) {
            T current;
            try {
                if (!enumerator.MoveNext()) yield break;
                current = enumerator.Current;
            } catch (OverflowException exception) {
                throw Corrupt(exception);
            }
            yield return current;
        }
    }
}
