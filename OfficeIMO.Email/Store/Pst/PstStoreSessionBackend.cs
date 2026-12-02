namespace OfficeIMO.Email.Store;

internal sealed class PstStoreSessionBackend : IEmailStoreSessionBackend {
    private readonly EmailStoreSessionLifetime _lifetime = new EmailStoreSessionLifetime();
    private readonly PstStoreReader _reader;

    internal PstStoreSessionBackend(Stream stream, EmailStoreFormat format,
        EmailStoreReaderOptions options, CancellationToken cancellationToken) {
        _reader = new PstStoreReader(options, _lifetime);
        _reader.Open(stream, format, loadCompleteIndexes: false, cancellationToken);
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
        _reader.EnumerateItemReferences(options, cancellationToken);

    internal void SetMailboxMigrationFolders(IEnumerable<EmailStoreFolderId> folders, CancellationToken cancellationToken) =>
        _reader.SetMailboxMigrationFolders(folders, cancellationToken);

    /// <summary>Requires the folder contents tables written by the managed PST writer.</summary>
    internal IEnumerable<EmailStoreItemReference> EnumerateVerificationItems(
        EmailStoreEnumerationOptions options, CancellationToken cancellationToken) =>
        _reader.EnumerateItemReferences(options, cancellationToken, requireIndexedContents: true);

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
        CancellationToken cancellationToken) =>
        _reader.ReadReferencedSummary(reference, cancellationToken);

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) =>
        _reader.ReadReferencedItem(reference, options, cancellationToken);

    internal EmailStoreStructuralValidationResult ValidateStructure(
        EmailStoreValidationOptions options, CancellationToken cancellationToken) =>
        _reader.ValidateStructure(options, cancellationToken);

    public void Dispose() => _lifetime.Dispose();
}
