namespace OfficeIMO.Email.Store;

/// <summary>Exposes the messages, calendar entries, tasks and contacts of one unencrypted Notes or Domino database through the common store session.</summary>
internal sealed class NsfStoreSessionBackend : IEmailStoreBulkReadBackend {
    private const string ItemIdPrefix = "nsf:item:";
    private const int MaximumUnreadableNotes = 1000;

    private readonly Stream _stream;
    private readonly EmailStoreReaderOptions _options;
    private readonly NsfDatabase _database;
    private readonly EmailStoreReadResources _resources;
    private readonly List<uint> _messages = new List<uint>();
    private readonly NsfFolderIndex _folders;
    private readonly NsfCalendarIndex _calendar = new NsfCalendarIndex();
    private readonly List<uint> _contacts = new List<uint>();
    private Dictionary<string, string?>? _addresses;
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
            _folders = new NsfFolderIndex(_database, options);
            Folders = IndexMessages(cancellationToken);
        }
    }

    public EmailStoreFormat Format => EmailStoreFormat.Nsf;
    public string DisplayName { get; }
    public long SourceLength { get; }
    public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    public IReadOnlyList<EmailDiagnostic> Diagnostics => _diagnostics;
    public EmailStoreReadResources Resources => _resources;

    public IDisposable? BeginBulkRead(CancellationToken cancellationToken) => null;

    private IReadOnlyList<EmailStoreFolderInfo> IndexMessages(CancellationToken cancellationToken) {
        var messages = new Dictionary<uint, EmailStoreSpecialFolderKind>();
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
                if (note.IsDeleted) continue;
                if (note.IsView) _folders.AddDesign(note, cancellationToken);
                if (!note.IsDocument) continue;
                NsfNoteKind kind = NsfMessageReader.Classify(note, cancellationToken);
                if (kind == NsfNoteKind.Contact) _contacts.Add(identifier);
                if (kind is NsfNoteKind.Appointment or NsfNoteKind.Task && !_calendar.Add(note, kind, cancellationToken)) continue;
                if (kind != NsfNoteKind.Other) {
                    if (_messages.Count >= _options.MaxItems) {
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItems),
                            _messages.Count + 1L, _options.MaxItems);
                    }
                    messages[identifier] = NsfFolderIndex.ComputeRole(note, kind, cancellationToken);
                    _messages.Add(identifier);
                } else {
                    otherDocuments++;
                }
            } catch (InvalidDataException) {
                if (++unreadableNotes > MaximumUnreadableNotes && unreadableNotes > readableNotes)
                    throw NsfSource.Invalid("Most of its notes are damaged.");
            }
        }

        _calendar.Complete();
        if (damagedBuckets > 0) {
            _diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_NSF_INDEX_DAMAGED",
                Count(damagedBuckets) + " parts of the note index are damaged. Messages can be missing.", "nsf:index"));
        }
        if (unreadableNotes > 0) {
            _diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_NSF_NOTE_UNREADABLE",
                Count(unreadableNotes) + " notes are damaged and were left out. They can be messages.", "nsf:index"));
        }
        if (_database.TrashCount > trashedNotes) {
            _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_TRASH_UNRESOLVED",
                "The database has " + Count(_database.TrashCount) + " notes in the trash, but only " + Count(trashedNotes) +
                " are marked. Deleted messages can be listed.", OfficeDiagnosticSeverity.Warning, "nsf:index"));
        }
        if (otherDocuments > 0) {
            _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_OTHER_DOCUMENTS",
                Count(otherDocuments) + " documents are not messages, calendar entries, tasks or contacts and are not listed, such as profiles.",
                OfficeDiagnosticSeverity.Information, "nsf:index"));
        }
        if (_calendar.HiddenCount > 0) {
            _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_CALENDAR_HIDDEN",
                Count(_calendar.HiddenCount) + " calendar entries or tasks are not listed, because Notes does not show them. They were declined, or are what is left of a repeating entry.",
                OfficeDiagnosticSeverity.Information, "nsf:index"));
        }
        IReadOnlyList<EmailStoreFolderInfo> folders = _folders.Build(messages, DisplayName, cancellationToken);
        _folders.Report(_diagnostics.Add);
        _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_READ_STATE_UNAVAILABLE",
            "Whether a message was read is not available.", OfficeDiagnosticSeverity.Information, "nsf:index"));
        return folders;
    }

    private static string Count(long value) => value.ToString(CultureInfo.InvariantCulture);

    public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        HashSet<string>? scope = null;
        if (options.FolderId is { } requested) {
            if (!Folders.Any(folder => folder.Id.Value == requested.Value))
                throw new KeyNotFoundException("The requested folder does not belong to this NSF session.");
            scope = new HashSet<string>(StringComparer.Ordinal) { requested.Value };
            if (options.IncludeDescendants) {
                // Parents are listed before their children.
                foreach (EmailStoreFolderInfo folder in Folders)
                    if (folder.ParentId is { } parentId && scope.Contains(parentId.Value)) scope.Add(folder.Id.Value);
            }
        }
        if (!options.IncludeRegularItems) yield break;
        int count = 0;
        foreach (uint identifier in _messages) {
            cancellationToken.ThrowIfCancellationRequested();
            string folderId = _folders.FindFolderId(identifier)!;
            if (scope != null && !scope.Contains(folderId)) continue;
            if (++count > options.MaxItems) yield break;
            yield return new EmailStoreItemReference(FormatIdentifier(identifier), folderId, isAssociated: false, isOrphaned: false);
        }
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        IReadOnlyList<NsfNote> notes = OpenNotes(reference, cancellationToken);
        NsfNoteKind kind = NsfMessageReader.Classify(notes[0], cancellationToken);
        if (kind == NsfNoteKind.Message) return CreateReader(reference, kind, cancellationToken).ReadSummary(notes[0]);
        return EmailStoreItemSummary.FromItem(ReadItem(reference, notes, kind, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.AttachmentContent & ~EmailStoreItemReadParts.EmbeddedItems
        }, cancellationToken));
    }

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        IReadOnlyList<NsfNote> notes = OpenNotes(reference, cancellationToken);
        return ReadItem(reference, notes, NsfMessageReader.Classify(notes[0], cancellationToken), options, cancellationToken);
    }

    private EmailStoreItem ReadItem(EmailStoreItemReference reference, IReadOnlyList<NsfNote> notes, NsfNoteKind kind,
        EmailStoreItemReadOptions options, CancellationToken cancellationToken) =>
        CreateReader(reference, kind, cancellationToken).ReadItem(notes, reference.Id.Value, reference.FolderId.Value,
            _folders.FolderPaths(notes[0].Identifier), name => FindAddress(name, cancellationToken), options, _resources);

    /// <summary>Finds the address of a contact by its full name. A name that several contacts have is not certain.</summary>
    private EmailAddress? FindAddress(string name, CancellationToken cancellationToken) {
        if (_addresses == null) {
            var addresses = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            foreach (uint identifier in _contacts) {
                try {
                    if (NsfNote.Open(_database, identifier, cancellationToken) is not { } note) continue;
                    note.LoadItems(cancellationToken);
                    var fields = new NsfFields(note, _options.MaxDecodedPropertyBytes, cancellationToken);
                    if (NsfContactProjection.FindAddress(fields) is not { } address) continue;
                    foreach (string fullName in fields.Texts("FullName").Select(value => NsfMessageReader.Abbreviate(value.Trim()))) {
                        addresses[fullName] = !addresses.TryGetValue(fullName, out string? known) ||
                            string.Equals(known, address, StringComparison.OrdinalIgnoreCase) ? address : null;
                    }
                } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
                    // Reading the contact itself reports the damage or the limit.
                }
            }
            _addresses = addresses;
        }
        string displayName = NsfMessageReader.Abbreviate(name);
        return _addresses.TryGetValue(displayName, out string? found) && found != null ? new EmailAddress(found, displayName, name) : null;
    }

    private NsfMessageReader CreateReader(EmailStoreItemReference reference, NsfNoteKind kind, CancellationToken cancellationToken) =>
        new NsfMessageReader(_database, kind, _options, reference.Id.Value, _diagnostics.Add, cancellationToken);

    private IReadOnlyList<NsfNote> OpenNotes(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string id = reference.Id.Value;
        if (reference.IsAssociated || reference.IsOrphaned || !id.StartsWith(ItemIdPrefix, StringComparison.Ordinal) ||
            !uint.TryParse(id.Substring(ItemIdPrefix.Length), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture,
                out uint identifier) || _folders.FindFolderId(identifier) is not { } folderId ||
            !string.Equals(reference.FolderId.Value, folderId, StringComparison.Ordinal) ||
            !string.Equals(FormatIdentifier(identifier), id, StringComparison.Ordinal)) {
            throw new KeyNotFoundException("The item reference does not belong to this NSF session.");
        }
        if (_stream.Length != SourceLength) throw new InvalidDataException("The email-store source changed after indexing; reopen the session.");
        return _calendar.NotesOf(identifier).Select(note => NsfNote.Open(_database, note, cancellationToken) ??
            throw NsfSource.Invalid("A message is missing.")).ToArray();
    }

    private static string FormatIdentifier(uint identifier) =>
        ItemIdPrefix + identifier.ToString("x8", CultureInfo.InvariantCulture);

    public void Dispose() => _resources.Dispose();
}
