namespace OfficeIMO.Email.Store;

/// <summary>Projects one EMLX item on demand and owns explicitly requested streaming attachment content.</summary>
internal sealed class EmlxStoreSessionBackend : IEmailStoreBulkReadBackend, IEmailStoreOriginalMessageBackend {
    private readonly Stream _stream;
    private readonly string? _sourceName;
    private readonly EmailStoreReaderOptions _options;
    private readonly EmailStoreReadResources _resources;
    private readonly EmailStoreItemReference _reference;
    private readonly EmailStoreItemSummary _summary;
    private readonly EmailStoreSourceGuard _sourceGuard;
    private readonly EmailStoreDiagnosticCollection _diagnostics = new EmailStoreDiagnosticCollection();

    internal EmlxStoreSessionBackend(Stream stream, string? sourceName, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, bool isSnapshot = false) {
        _stream = stream;
        _sourceName = sourceName;
        _options = options;
        _resources = new EmailStoreReadResources(options);
        SourceLength = stream.Length;
        _resources.SourceBytes = SourceLength;
        _sourceGuard = new EmailStoreSourceGuard(stream, SourceLength, options.MaxInputBytes, _resources.Dispose, cancellationToken, isSnapshot);
        EmailStoreReadResult index = new EmlxStoreReader(options, includeAttachmentContent: false,
            includeEmbeddedMessages: false).Read(stream, sourceName, cancellationToken);
        DisplayName = index.Store.DisplayName;
        EmailStoreFolder folder = index.Store.Folders.Single();
        EmailStoreItem item = folder.Items.Single();
        _summary = EmailStoreItemSummary.FromItem(item);
        _reference = new EmailStoreItemReference(item.Id.Value, folder.Id.Value, false, false, _summary);
        Folders = new[] { new EmailStoreFolderInfo(folder.Id.Value, null, folder.Name, 1, 0) };
        AddDiagnostics(index.Diagnostics);
        ValidateSource(cancellationToken);
    }

    public EmailStoreFormat Format => EmailStoreFormat.Emlx;
    public string? DisplayName { get; }
    public long SourceLength { get; }
    public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    public IReadOnlyList<EmailDiagnostic> Diagnostics => _diagnostics;
    public EmailStoreReadResources Resources => _resources;

    public IDisposable? BeginBulkRead(CancellationToken cancellationToken) =>
        _sourceGuard.BeginBulkRead(() => _stream, ownsStream: false, cancellationToken);

    public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FolderId is { } requested && requested.Value != _reference.FolderId.Value) {
            throw new KeyNotFoundException("The requested folder does not belong to this EMLX session.");
        }
        if (options.IncludeRegularItems) yield return _reference;
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        ValidateReference(reference, cancellationToken);
        return _summary;
    }

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        ValidateReference(reference, cancellationToken);
        bool includeContent = options.Includes(EmailStoreItemReadParts.AttachmentContent);
        // A single-message load closes the store before returning, so only its document can own retained files.
        EmailStoreReadResources? documentResources = _options.EmlxDocumentResources;
        EmailStoreReadResult result = new EmlxStoreReader(_options, includeContent, options.MaxDecodedPropertyBytes,
            options.Includes(EmailStoreItemReadParts.EmbeddedItems), documentResources ?? _resources,
            documentResources != null || options.PreferStreamingAttachmentContent, keepsOriginal: options.KeepsOriginal)
            .Read(_stream, _sourceName, cancellationToken);
        EmailStoreItem item = result.Store.Folders.Single().Items.Single();
        if (_options.EmlxMessageOptions is { ContentStorage: EmailReadContentStorage.Memory } message &&
            (message.PreserveRawSource || item.Document.Protection.IsProtected)) {
            _stream.Position = 0;
            item.Document.RawSource = EmailByteReader.ReadAll(_stream, _options.MaxInputBytes, cancellationToken);
            item.Document.MimeSubjectEditSource = null;
        }
        ValidateSource(cancellationToken);
        AddDiagnostics(result.Diagnostics);
        return item;
    }

    public byte[]? ReadOriginalMessage(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        ValidateReference(reference, cancellationToken);
        byte[]? message = EmlxStoreReader.ReadOriginalMessage(_stream, _sourceName, _options, cancellationToken);
        ValidateSource(cancellationToken);
        return message;
    }

    private void ValidateReference(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (reference.Id != _reference.Id || reference.FolderId != _reference.FolderId || reference.IsAssociated || reference.IsOrphaned) {
            throw new KeyNotFoundException("The item reference does not belong to this EMLX session.");
        }
        ValidateSource(cancellationToken);
    }

    private void ValidateSource(CancellationToken cancellationToken) => _sourceGuard.Validate(_stream, cancellationToken);

    private void AddDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) _diagnostics.Add(diagnostic);
    }

    public void Dispose() => _resources.Dispose();
}
