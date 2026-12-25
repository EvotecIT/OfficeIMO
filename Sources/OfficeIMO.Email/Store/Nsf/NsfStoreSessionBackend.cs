namespace OfficeIMO.Email.Store;

/// <summary>Exposes the messages of one unencrypted Notes or Domino mail database through the common store session.</summary>
internal sealed class NsfStoreSessionBackend : IEmailStoreBulkReadBackend {
    private const string FolderId = "nsf:folder:all";
    private const string ItemIdPrefix = "nsf:item:";
    private const int MaximumUnreadableNotes = 1000;

    private readonly Stream _stream;
    private readonly EmailStoreReaderOptions _options;
    private readonly NsfDatabase _database;
    private readonly EmailStoreReadResources _resources;
    private readonly List<uint> _messages = new List<uint>();
    private readonly HashSet<uint> _messageIdentifiers;
    private readonly EmailStoreDiagnosticCollection _diagnostics = new EmailStoreDiagnosticCollection();

    internal NsfStoreSessionBackend(Stream stream, string? sourceName, EmailStoreReaderOptions options,
        CancellationToken cancellationToken) {
        _stream = stream;
        _options = options;
        _resources = new EmailStoreReadResources(options);
        DisplayName = string.IsNullOrWhiteSpace(sourceName)
            ? "Mailbox" : Path.GetFileNameWithoutExtension(sourceName) ?? "Mailbox";
        var source = new NsfSource(stream);
        SourceLength = source.Length;
        _resources.SourceBytes = SourceLength;
        using (source.BeginIndexing()) {
            _database = new NsfDatabase(source, _diagnostics.Add, cancellationToken);
            IndexMessages(cancellationToken);
        }
        _messageIdentifiers = new HashSet<uint>(_messages);
        Folders = new[] { new EmailStoreFolderInfo(FolderId, null, DisplayName, _messages.Count, 0) };
    }

    public EmailStoreFormat Format => EmailStoreFormat.Nsf;
    public string DisplayName { get; }
    public long SourceLength { get; }
    public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => _diagnostics;
    public EmailStoreReadResources Resources => _resources;

    public IDisposable? BeginBulkRead(CancellationToken cancellationToken) => null;

    private void IndexMessages(CancellationToken cancellationToken) {
        long damagedBuckets = 0;
        long unreadableNotes = 0;
        long readableNotes = 0;
        long otherDocuments = 0;
        long trashedNotes = 0;
        foreach (uint identifier in _database.EnumerateIdentifiers(() => damagedBuckets++, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                NsfNote? note = NsfNote.Open(_database, identifier, cancellationToken);
                if (note == null) continue;
                readableNotes++;
                if (note.IsInTrash) trashedNotes++;
                if (!note.IsDocument || note.IsDeleted) continue;
                if (NsfMessageReader.IsMail(note, cancellationToken)) {
                    if (_messages.Count >= _options.MaxItemCount) {
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItemCount),
                            _messages.Count + 1L, _options.MaxItemCount);
                    }
                    _messages.Add(identifier);
                } else {
                    otherDocuments++;
                }
            } catch (InvalidDataException) {
                if (++unreadableNotes > MaximumUnreadableNotes && unreadableNotes > readableNotes)
                    throw NsfSource.Invalid("Most of its notes are damaged.");
            }
        }

        if (damagedBuckets > 0) {
            _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_NSF_INDEX_DAMAGED",
                Count(damagedBuckets) + " parts of the note index are damaged. Messages can be missing.", "nsf:index"));
        }
        if (unreadableNotes > 0) {
            _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_NSF_NOTE_UNREADABLE",
                Count(unreadableNotes) + " notes are damaged and were left out. They can be messages.", "nsf:index"));
        }
        if (_database.TrashCount > trashedNotes) {
            _diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_NSF_TRASH_UNRESOLVED",
                "The database has " + Count(_database.TrashCount) + " notes in the trash, but only " + Count(trashedNotes) +
                " are marked. Deleted messages can be listed.", OfficeDiagnosticSeverity.Warning, "nsf:index"));
        }
        if (otherDocuments > 0) {
            _diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_NSF_OTHER_DOCUMENTS",
                Count(otherDocuments) + " documents are not messages and are not listed, such as profiles, calendar entries and contacts.",
                OfficeDiagnosticSeverity.Information, "nsf:index"));
        }
        _diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_NSF_FOLDERS_UNAVAILABLE",
            "All messages are listed in one folder. The Notes folders and the read state are not read.",
            OfficeDiagnosticSeverity.Information, FolderId));
    }

    private static string Count(long value) => value.ToString(CultureInfo.InvariantCulture);

    public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FolderId is { } requested && !string.Equals(requested.Value, FolderId, StringComparison.Ordinal))
            throw new KeyNotFoundException("The requested folder does not belong to this NSF session.");
        if (!options.IncludeRegularItems) yield break;
        int count = Math.Min(options.MaxItems, _messages.Count);
        for (int index = 0; index < count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return new EmailStoreItemReference(FormatIdentifier(_messages[index]), FolderId,
                isAssociated: false, isOrphaned: false);
        }
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        NsfNote note = OpenNote(reference, cancellationToken);
        return CreateReader(reference, cancellationToken).ReadSummary(note);
    }

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        NsfNote note = OpenNote(reference, cancellationToken);
        return CreateReader(reference, cancellationToken).ReadItem(note, reference.Id.Value, FolderId, options, _resources);
    }

    private NsfMessageReader CreateReader(EmailStoreItemReference reference, CancellationToken cancellationToken) =>
        new NsfMessageReader(_database, _options, reference.Id.Value, _diagnostics.Add, cancellationToken);

    private NsfNote OpenNote(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string id = reference.Id.Value;
        if (!string.Equals(reference.FolderId.Value, FolderId, StringComparison.Ordinal) || reference.IsAssociated ||
            reference.IsOrphaned || !id.StartsWith(ItemIdPrefix, StringComparison.Ordinal) ||
            !uint.TryParse(id.Substring(ItemIdPrefix.Length), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture,
                out uint identifier) || !_messageIdentifiers.Contains(identifier) ||
            !string.Equals(FormatIdentifier(identifier), id, StringComparison.Ordinal)) {
            throw new KeyNotFoundException("The item reference does not belong to this NSF session.");
        }
        if (_stream.Length != SourceLength) throw new InvalidDataException("The email-store source changed after indexing; reopen the session.");
        return NsfNote.Open(_database, identifier, cancellationToken) ?? throw NsfSource.Invalid("A message is missing.");
    }

    private static string FormatIdentifier(uint identifier) =>
        ItemIdPrefix + identifier.ToString("x8", CultureInfo.InvariantCulture);

    public void Dispose() => _resources.Dispose();
}
