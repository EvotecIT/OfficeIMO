namespace OfficeIMO.Email.Store;

/// <summary>Exposes active messages in one DBX message database through the common store session.</summary>
internal sealed class DbxStoreSessionBackend : IEmailStoreSessionBackend {
    private const string FolderId = "dbx:folder:root";
    private const string MessageIdPrefix = "dbx:item:";
    private const uint ReadFlag = 0x80;
    private const uint AttachmentFlag = 0x4000;

    private readonly Stream? _source;
    private readonly Func<Stream>? _openSource;
    private readonly EmailStoreReaderOptions _options;
    private readonly EmailStoreSourceGuard _guard;
    private readonly EmailStoreReadResources _resources;
    private readonly bool _ownsResources;
    private readonly List<uint> _records;
    private readonly HashSet<uint> _recordAddresses;
    private readonly EmailStoreDiagnosticCollection _diagnostics = new EmailStoreDiagnosticCollection();
    private bool _bulkReadActive;

    internal DbxStoreSessionBackend(Stream source, string? sourceName, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, bool isSnapshot = false)
        : this(source, null, sourceName, options, cancellationToken, null, 0, isSnapshot) { }

    internal DbxStoreSessionBackend(Stream input, Func<Stream> openSource, string? sourceName,
        EmailStoreReaderOptions options, CancellationToken cancellationToken,
        EmailStoreReadResources resources, int indexedItemCount)
        : this(input, openSource, sourceName, options, cancellationToken, resources, indexedItemCount,
            isSnapshot: false) { }

    private DbxStoreSessionBackend(Stream input, Func<Stream>? openSource, string? sourceName,
        EmailStoreReaderOptions options, CancellationToken cancellationToken,
        EmailStoreReadResources? resources, int indexedItemCount, bool isSnapshot) {
        _source = openSource == null ? input : null;
        _openSource = openSource;
        _options = options;
        _resources = resources ?? new EmailStoreReadResources(options);
        _ownsResources = resources == null;
        DisplayName = string.IsNullOrWhiteSpace(sourceName)
            ? "Mailbox" : Path.GetFileNameWithoutExtension(sourceName) ?? "Mailbox";
        try {
            SourceLength = input.Length;
            _guard = new EmailStoreSourceGuard(input, SourceLength, options.MaxInputBytes, _resources.Dispose,
                cancellationToken, isSnapshot);
            _records = new DbxDatabase(input, options).ReadIndex(folderDatabase: false, cancellationToken,
                indexedItemCount);
            _recordAddresses = new HashSet<uint>(_records);
            _guard.Validate(input, cancellationToken);
        } catch {
            if (_ownsResources) _resources.Dispose();
            throw;
        }
        Folders = new[] { new EmailStoreFolderInfo(FolderId, null, DisplayName, _records.Count, 0) };
    }

    public EmailStoreFormat Format => EmailStoreFormat.Dbx;
    public string DisplayName { get; }
    public long SourceLength { get; }
    public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => _diagnostics;

    internal IDisposable BeginBulkRead(CancellationToken cancellationToken) {
        if (_bulkReadActive) throw new InvalidOperationException("A DBX bulk read is already active.");
        ValidateBulkSource(cancellationToken);
        var scope = new BulkReadScope(this, cancellationToken);
        _bulkReadActive = true;
        return scope;
    }

    private void ValidateBulkSource(CancellationToken cancellationToken) {
        using Stream? owned = _openSource?.Invoke();
        _guard.Validate(owned ?? _source!, cancellationToken);
    }

    public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FolderId is { } requested && !string.Equals(requested.Value, FolderId, StringComparison.Ordinal))
            throw new KeyNotFoundException("The requested folder does not belong to this DBX session.");
        if (!options.IncludeRegularItems) yield break;
        int count = Math.Min(options.MaxItems, _records.Count);
        for (int index = 0; index < count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            string id = MessageIdPrefix + _records[index].ToString("x8", CultureInfo.InvariantCulture);
            yield return new EmailStoreItemReference(id, FolderId, isAssociated: false, isOrphaned: false);
        }
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        uint address = GetAddress(reference);
        using Stream? owned = _openSource?.Invoke();
        Stream input = owned ?? _source!;
        using Stream message = OpenIndexedMessage(input, address, cancellationToken,
            out DbxIndexedRecord record, out uint? flags, out DateTimeOffset? receivedDate);
        var diagnostics = new List<EmailDiagnostic>();
        EmailDocument document;
        try {
            document = MimeHeaderParser.ReadEnvelope(message, EmailStoreMessageReader.CreateOptions(_options),
                diagnostics, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw EmailStoreMessageReader.ConvertLimit(exception);
        }
        ApplyIndexedMetadata(document, record, _options.MaxDecodedPropertyBytesPerItem, 0, cancellationToken);
        _guard.Validate(input, cancellationToken, verifyFingerprint: !_bulkReadActive);
        document.ReceivedDate ??= receivedDate;
        CopyDiagnostics(diagnostics, reference.Id.Value);
        bool? hasAttachments = flags.HasValue ? (flags.Value & AttachmentFlag) != 0 : null;
        bool? isRead = flags.HasValue ? (flags.Value & ReadFlag) != 0 : document.MessageMetadata.IsRead;
        return new EmailStoreItemSummary(document, hasAttachments, isRead, isHeaderOnly: false);
    }

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        uint address = GetAddress(reference);
        using Stream? owned = _openSource?.Invoke();
        return ReadItem(owned ?? _source!, address, reference, options, cancellationToken);
    }

    private EmailStoreItem ReadItem(Stream input, uint address, EmailStoreItemReference reference,
        EmailStoreItemReadOptions options, CancellationToken cancellationToken) {
        using Stream message = OpenIndexedMessage(input, address, cancellationToken,
            out DbxIndexedRecord record, out uint? flags, out DateTimeOffset? receivedDate);
        bool includeAttachments = options.Includes(EmailStoreItemReadParts.AttachmentContent);
        bool includeEmbedded = options.Includes(EmailStoreItemReadParts.EmbeddedItems);

        using EmailReadResult result = EmailStoreMessageReader.Read(message, _options, cancellationToken,
            includeAttachments, options.MaxDecodedPropertyBytes, includeEmbedded, options.PreferStreamingAttachmentContent);
        if (result.Document.Format != EmailFileFormat.Eml)
            throw DbxDatabase.Invalid("The indexed payload is not an RFC message.");
        long maximumDecodedBytes = Math.Min(options.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytesPerItem,
            _options.MaxDecodedPropertyBytesPerItem);
        ApplyIndexedMetadata(result.Document, record, maximumDecodedBytes,
            result.ProcessingBudget.DecodedPropertyBytes, cancellationToken);
        _guard.Validate(input, cancellationToken, verifyFingerprint: !_bulkReadActive);
        _resources.Adopt(result);
        CopyDiagnostics(result.Diagnostics, reference.Id.Value);

        EmailDocument document = result.Document;
        document.ReceivedDate ??= receivedDate;
        document.Properties["EmailStore:Format"] = Format.ToString();
        document.Properties["EmailStore:FolderId"] = FolderId;
        document.Properties["EmailStore:ItemId"] = reference.Id.Value;
        if (flags.HasValue) {
            document.MessageMetadata.IsRead = (flags.Value & ReadFlag) != 0;
            document.MessageMetadata.IsDraft = (flags.Value & 0x08) != 0;
        }

        EmailStoreItemReadParts loaded = EmailStoreItemReadParts.All;
        if (!includeAttachments) loaded &= ~EmailStoreItemReadParts.AttachmentContent;
        if (!includeEmbedded) loaded &= ~EmailStoreItemReadParts.EmbeddedItems;
        return new EmailStoreItem(reference.Id.Value, FolderId, document, loadedParts: loaded, format: Format);
    }

    private Stream OpenIndexedMessage(Stream input, uint address, CancellationToken cancellationToken,
        out DbxIndexedRecord record, out uint? flags, out DateTimeOffset? receivedDate) {
        _guard.Validate(input, cancellationToken, verifyFingerprint: !_bulkReadActive);
        var database = new DbxDatabase(input, _options);
        record = database.ReadIndexedRecord(address, cancellationToken);
        flags = record.ReadUInt32(0x01, cancellationToken);
        receivedDate = ReadReceivedDate(record, address, cancellationToken);
        uint firstFragment = record.ReadUInt32(0x04, cancellationToken) ?? 0;
        return database.OpenMessage(firstFragment, cancellationToken);
    }

    private static void ApplyIndexedMetadata(EmailDocument document, DbxIndexedRecord record,
        long maximumDecodedBytes, long previousDecodedBytes, CancellationToken cancellationToken) {
        EmailMessageMetadata metadata = document.MessageMetadata;
        metadata.NormalizedSubject ??= record.ReadString(0x05, cancellationToken, maximumDecodedBytes, previousDecodedBytes);
        if (!metadata.Importance.HasValue) {
            metadata.Importance = record.ReadUInt32(0x10, cancellationToken) switch {
                1 => EmailMessageImportance.High,
                3 => EmailMessageImportance.Normal,
                5 => EmailMessageImportance.Low,
                _ => null
            };
        }
        if (!metadata.DeclaredSize.HasValue) {
            // This native hint can be inaccurate; fragment lengths alone enforce the message budget.
            uint? size = record.ReadUInt32(0x11, cancellationToken);
            if (size.HasValue && size.Value <= int.MaxValue) metadata.DeclaredSize = (int)size.Value;
        }
    }

    private DateTimeOffset? ReadReceivedDate(DbxIndexedRecord record, uint address,
        CancellationToken cancellationToken) {
        ulong? value = record.ReadUInt64(0x12, cancellationToken);
        if (!value.HasValue || value.Value == 0) return null;
        if (value.Value <= (ulong)DateTimeOffset.MaxValue.ToFileTime())
            return new DateTimeOffset(DateTime.FromFileTimeUtc((long)value.Value));
        _diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_DBX_RECEIVED_TIME_INVALID",
            "The indexed DBX received time is outside the supported date range.",
            OfficeDiagnosticSeverity.Warning,
            MessageIdPrefix + address.ToString("x8", CultureInfo.InvariantCulture)));
        return null;
    }

    private void CopyDiagnostics(IEnumerable<EmailDiagnostic> diagnostics, string itemId) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            OfficeDiagnosticSeverity severity = diagnostic.Severity switch {
                OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            };
            string location = diagnostic.Location == null ? itemId : itemId + "/" + diagnostic.Location;
            _diagnostics.Add(new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message, severity, location,
                diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue,
                diagnostic.MaximumValue, diagnostic.Disposition, diagnostic.DataLossRisk, diagnostic.SuggestedAction,
                diagnostic.IsRetryable));
        }
    }

    public void Dispose() { if (_ownsResources) _resources.Dispose(); }

    private sealed class BulkReadScope : IDisposable {
        private readonly DbxStoreSessionBackend _owner;
        private readonly CancellationToken _cancellationToken;
        private bool _disposed;

        internal BulkReadScope(DbxStoreSessionBackend owner, CancellationToken cancellationToken) {
            _owner = owner;
            _cancellationToken = cancellationToken;
        }

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            _owner._bulkReadActive = false;
            _owner.ValidateBulkSource(_cancellationToken);
        }
    }

    private uint GetAddress(EmailStoreItemReference reference) {
        if (!string.Equals(reference.FolderId.Value, FolderId, StringComparison.Ordinal) ||
            reference.IsAssociated || reference.IsOrphaned ||
            !reference.Id.Value.StartsWith(MessageIdPrefix, StringComparison.Ordinal) ||
            reference.Id.Value.Length != MessageIdPrefix.Length + 8 ||
            !uint.TryParse(reference.Id.Value.Substring(MessageIdPrefix.Length), NumberStyles.AllowHexSpecifier,
                CultureInfo.InvariantCulture, out uint address) || !_recordAddresses.Contains(address)) {
            throw new KeyNotFoundException("The item reference does not belong to this DBX session.");
        }
        return address;
    }
}
