using OfficeIMO.Email;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Reader.Email;

/// <summary>Item-at-a-time Reader ingestion for bounded PST, OST, OLM, EMLX, and mailbox-directory sessions.</summary>
public static class EmailStoreItemReader {
    /// <summary>
    /// Lazily selects and projects one store item at a time. The source session and deferred attachment streams
    /// remain open only for the lifetime of the returned enumeration.
    /// </summary>
    public static IEnumerable<ReaderEmailStoreItemResult> Read(
        string path,
        ReaderOptions? readerOptions = null,
        ReaderEmailStoreOptions? emailStoreOptions = null,
        CancellationToken cancellationToken = default) {
        return Read(OfficeDocumentReader.Default, path, readerOptions,
            emailStoreOptions, cancellationToken);
    }

    /// <summary>
    /// Lazily selects and projects one store item at a time through the supplied Reader's configured
    /// HTML, RTF, attachment, and other modular handlers.
    /// </summary>
    public static IEnumerable<ReaderEmailStoreItemResult> Read(
        OfficeDocumentReader reader,
        string path,
        ReaderOptions? readerOptions = null,
        ReaderEmailStoreOptions? emailStoreOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(path);
        var effective = DocumentReaderEngine.NormalizeOptions(readerOptions);
        return reader.Scope(ReadCore(path, effective,
            ReaderEmailStoreOptionsCloner.CloneOrDefault(emailStoreOptions), cancellationToken), effective);
    }

    /// <summary>
    /// Reads and projects one explicitly selected store item by its stable source identifier.
    /// References are enumerated as lightweight rows until the requested identifier is found; unrelated
    /// item bodies and attachment payloads are not materialized.
    /// </summary>
    public static ReaderEmailStoreItemResult ReadById(
        OfficeDocumentReader reader,
        string path,
        string itemId,
        ReaderOptions? readerOptions = null,
        ReaderEmailStoreOptions? emailStoreOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(itemId);
        var effective = DocumentReaderEngine.NormalizeOptions(readerOptions);
        return reader.Scope(ReadByIdCore(
            path,
            itemId,
            effective,
            ReaderEmailStoreOptionsCloner.CloneOrDefault(emailStoreOptions),
            cancellationToken), effective).Single();
    }

    private static IEnumerable<ReaderEmailStoreItemResult> ReadCore(
        string path,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(
            adapterOptions, readerOptions);
        EmailLoadOptions messageOptions = EmailStoreReaderAdapter.CreateMessageOptions(adapterOptions, effective);
        using (EmailStore session = EmailStore.Open(path, effective, cancellationToken)) {
            var hierarchyDiagnostics = new List<EmailDiagnostic>();
            IReadOnlyDictionary<string, string> folderPaths =
                EmailStoreReaderProjection.BuildFolderPaths(
                    session.Folders.Select(folder => new FolderPathNode(
                        folder.Id.Value, folder.ParentId?.Value, folder.Name)).ToArray(),
                    hierarchyDiagnostics,
                    cancellationToken);
            EmailDiagnostic[] openingDiagnostics = hierarchyDiagnostics
                .Concat(session.Diagnostics.Select(EmailStoreReaderProjection.MapDiagnostic))
                .ToArray();
            // Taken before the selection starts so warnings it records reach the next projected item.
            int diagnosticCursor = session.Diagnostics.Count;
            int probeLimit = adapterOptions.MaxStreamedItems == int.MaxValue
                ? int.MaxValue
                : adapterOptions.MaxStreamedItems + 1;
            EmailStoreQuery? query = adapterOptions.Query == null
                ? null
                : EmailStoreReaderProjection.CopyQuery(adapterOptions.Query,
                    Math.Min(adapterOptions.Query.MaxResults, adapterOptions.MaxStreamedItems));
            IEnumerable<EmailStoreSearchCandidate> candidates = query == null
                ? session.EnumerateItems(new EmailStoreEnumerationOptions {
                    IncludeAssociatedItems = EmailStoreReaderProjection.GetStoreOptions(adapterOptions).IncludeAssociatedItems,
                    IncludeOrphanedItems = EmailStoreReaderProjection.GetStoreOptions(adapterOptions).IncludeOrphanedItems,
                    MaxItems = probeLimit
                }, cancellationToken).Select(reference => new EmailStoreSearchCandidate(reference))
                : session.EnumerateCandidates(query,
                    exception => EmailStoreReaderProjection.CanSkip(adapterOptions, exception), cancellationToken);

            var cursor = new EmailDocumentProjectionCursor();
            int attempted = 0;
            int itemIndex = 0;
            foreach (EmailStoreSearchCandidate candidate in candidates) {
                cancellationToken.ThrowIfCancellationRequested();
                EmailStoreItemReference reference = candidate.Reference;
                if (candidate.Error != null) {
                    // The query could not be tested against this item, so it doesn't count toward MaxItems.
                    yield return CreateSkippedResult(session, reference, summary: null,
                        BuildLogicalPath(path, reference, folderPaths), candidate.Error,
                        itemIndex++ == 0 ? openingDiagnostics : null, ref diagnosticCursor);
                    continue;
                }
                if (attempted >= adapterOptions.MaxStreamedItems) yield break;
                attempted++;
                yield return ProjectReference(
                    session,
                    reference,
                    candidate.Summary,
                    itemIndex++,
                    path,
                    readerOptions,
                    adapterOptions,
                    messageOptions,
                    folderPaths,
                    openingDiagnostics,
                    cursor,
                    ref diagnosticCursor,
                    cancellationToken);
            }
        }
    }

    private static IEnumerable<ReaderEmailStoreItemResult> ReadByIdCore(
        string path,
        string itemId,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(
            adapterOptions, readerOptions);
        EmailLoadOptions messageOptions = EmailStoreReaderAdapter.CreateMessageOptions(adapterOptions, effective);
        using (EmailStore session = EmailStore.Open(path, effective, readerOptions.OpenFile, cancellationToken)) {
            var hierarchyDiagnostics = new List<EmailDiagnostic>();
            IReadOnlyDictionary<string, string> folderPaths =
                EmailStoreReaderProjection.BuildFolderPaths(
                    session.Folders.Select(folder => new FolderPathNode(
                        folder.Id.Value, folder.ParentId?.Value, folder.Name)).ToArray(),
                    hierarchyDiagnostics,
                    cancellationToken);
            EmailDiagnostic[] openingDiagnostics = hierarchyDiagnostics
                .Concat(session.Diagnostics.Select(EmailStoreReaderProjection.MapDiagnostic))
                .ToArray();
            EmailStoreReaderOptions storeOptions =
                EmailStoreReaderProjection.GetStoreOptions(adapterOptions);
            EmailStoreItemReference? reference = session.EnumerateItems(
                    new EmailStoreEnumerationOptions {
                        IncludeAssociatedItems = storeOptions.IncludeAssociatedItems,
                        IncludeOrphanedItems = storeOptions.IncludeOrphanedItems,
                        MaxItems = storeOptions.MaxItems
                    },
                    cancellationToken)
                .FirstOrDefault(candidate =>
                    string.Equals(candidate.Id.Value, itemId, StringComparison.Ordinal));
            if (reference == null) {
                throw new KeyNotFoundException("Email-store item '" + itemId + "' was not found.");
            }
            var cursor = new EmailDocumentProjectionCursor();
            int diagnosticCursor = session.Diagnostics.Count;
            yield return ProjectReference(
                session,
                reference,
                completeSummary: null,
                itemIndex: 0,
                path,
                readerOptions,
                adapterOptions,
                messageOptions,
                folderPaths,
                openingDiagnostics,
                cursor,
                ref diagnosticCursor,
                cancellationToken);
        }
    }

    private static ReaderEmailStoreItemResult ProjectReference(
        EmailStore session,
        EmailStoreItemReference reference,
        EmailStoreItemSummary? completeSummary,
        int itemIndex,
        string path,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        EmailLoadOptions messageOptions,
        IReadOnlyDictionary<string, string> folderPaths,
        IReadOnlyList<EmailDiagnostic> openingDiagnostics,
        EmailDocumentProjectionCursor cursor,
        ref int diagnosticCursor,
        CancellationToken cancellationToken) {
        string logicalPath = BuildLogicalPath(path, reference, folderPaths);
        // A PST or OST folder row can omit fields such as the sender address, so it only describes an unreadable item.
        EmailStoreItemSummary? summary = completeSummary ?? reference.Summary;
        try {
            summary = completeSummary ?? session.ReadSummary(reference, cancellationToken);
            EmailStoreItem item = session.ReadItem(reference,
                EmailStoreReaderProjection.GetItemReadOptions(adapterOptions), cancellationToken);
            var itemDiagnostics = new List<EmailDiagnostic>();
            AddNewStoreDiagnostics(session, itemDiagnostics, ref diagnosticCursor);
            IReadOnlyList<ReaderChunk> chunks =
                EmailReaderProjection.ProjectEmailDocumentToChunks(
                    item.Document,
                    logicalPath,
                    itemDiagnostics,
                    path,
                    readerOptions,
                    cursor,
                    cancellationToken, out IReadOnlyList<EmailDiagnostic> projectedDiagnostics,
                    messageOptions: messageOptions, concealedTextPolicy: adapterOptions.ConcealedTextPolicy, parts: EmailStoreReaderProjection.GetItemReadOptions(adapterOptions).Parts);
            return new ReaderEmailStoreItemResult(
                reference, summary, logicalPath, chunks, projectedDiagnostics,
                itemIndex == 0 ? openingDiagnostics : null);
        } catch (Exception exception) when (EmailStoreReaderProjection.CanSkip(adapterOptions, exception)) {
            return CreateSkippedResult(session, reference, summary, logicalPath, exception,
                itemIndex == 0 ? openingDiagnostics : null, ref diagnosticCursor);
        }
    }

    private static string BuildLogicalPath(string path, EmailStoreItemReference reference,
        IReadOnlyDictionary<string, string> folderPaths) {
        string folderPath = folderPaths.TryGetValue(reference.FolderId.Value, out string? value)
            ? value
            : "_unknown-folder";
        return EmailStoreReaderProjection.BuildItemPath(
            path, folderPath, reference.Id.Value, reference.IsAssociated, reference.IsOrphaned);
    }

    private static ReaderEmailStoreItemResult CreateSkippedResult(EmailStore session,
        EmailStoreItemReference reference, EmailStoreItemSummary? summary, string logicalPath, Exception exception,
        IReadOnlyList<EmailDiagnostic>? openingDiagnostics, ref int diagnosticCursor) {
        var itemDiagnostics = new List<EmailDiagnostic>();
        AddNewStoreDiagnostics(session, itemDiagnostics, ref diagnosticCursor);
        itemDiagnostics.Add(EmailStoreReaderProjection.CreateSkippedDiagnostic(reference, exception));
        return new ReaderEmailStoreItemResult(
            reference, summary, logicalPath,
            Array.Empty<ReaderChunk>(), itemDiagnostics, openingDiagnostics);
    }

    private static void AddNewStoreDiagnostics(EmailStore session,
        ICollection<EmailDiagnostic> target, ref int diagnosticCursor) {
        IReadOnlyList<EmailDiagnostic> diagnostics = session.Diagnostics;
        while (diagnosticCursor < diagnostics.Count) {
            target.Add(EmailStoreReaderProjection.MapDiagnostic(diagnostics[diagnosticCursor++]));
        }
    }
}
