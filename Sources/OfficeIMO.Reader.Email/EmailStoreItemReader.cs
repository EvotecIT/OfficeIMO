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
        using (EmailStoreSession session = EmailStoreSession.Open(path, effective, cancellationToken)) {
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
            int probeLimit = adapterOptions.MaxItems == int.MaxValue
                ? int.MaxValue
                : adapterOptions.MaxItems + 1;
            EmailStoreQuery? query = adapterOptions.Query == null
                ? null
                : EmailStoreReaderProjection.CopyQuery(adapterOptions.Query,
                    Math.Min(adapterOptions.Query.MaxResults, adapterOptions.MaxItems));
            // Items the query could not be tested against are returned as skipped results and don't count toward MaxItems.
            var unreadable = new Queue<(EmailStoreItemReference Reference, Exception Error)>();
            IEnumerable<EmailStoreItemReference> references = query == null
                ? session.EnumerateItems(new EmailStoreEnumerationOptions {
                    IncludeAssociatedItems = EmailStoreReaderProjection.GetStoreOptions(adapterOptions).IncludeAssociatedItems,
                    IncludeOrphanedItems = EmailStoreReaderProjection.GetStoreOptions(adapterOptions).IncludeOrphanedItems,
                    MaxItems = probeLimit
                }, cancellationToken)
                : session.EnumerateMatches(query, (reference, exception) => {
                    if (!EmailStoreReaderProjection.CanSkip(adapterOptions, exception)) return false;
                    unreadable.Enqueue((reference, exception));
                    return true;
                }, cancellationToken).Select(result => result.Reference);

            var cursor = new EmailDocumentProjectionCursor();
            int attempted = 0;
            int itemIndex = 0;
            foreach (EmailStoreItemReference reference in references) {
                cancellationToken.ThrowIfCancellationRequested();
                if (attempted >= adapterOptions.MaxItems) yield break;
                attempted++;
                while (unreadable.Count > 0) yield return SkipUnreadable(unreadable.Dequeue());
                yield return ProjectReference(
                    session,
                    reference,
                    itemIndex++,
                    path,
                    readerOptions,
                    adapterOptions,
                    folderPaths,
                    openingDiagnostics,
                    cursor,
                    ref diagnosticCursor,
                    cancellationToken);
            }
            while (unreadable.Count > 0) yield return SkipUnreadable(unreadable.Dequeue());

            ReaderEmailStoreItemResult SkipUnreadable((EmailStoreItemReference Reference, Exception Error) item) =>
                CreateSkippedResult(session, item.Reference, summary: null,
                    BuildLogicalPath(path, item.Reference, folderPaths), item.Error,
                    itemIndex++ == 0 ? openingDiagnostics : null, ref diagnosticCursor);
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
        using (EmailStoreSession session = EmailStoreSession.Open(path, effective, cancellationToken)) {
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
                        MaxItems = storeOptions.MaxItemCount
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
                itemIndex: 0,
                path,
                readerOptions,
                adapterOptions,
                folderPaths,
                openingDiagnostics,
                cursor,
                ref diagnosticCursor,
                cancellationToken);
        }
    }

    private static ReaderEmailStoreItemResult ProjectReference(
        EmailStoreSession session,
        EmailStoreItemReference reference,
        int itemIndex,
        string path,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        IReadOnlyDictionary<string, string> folderPaths,
        IReadOnlyList<EmailDiagnostic> openingDiagnostics,
        EmailDocumentProjectionCursor cursor,
        ref int diagnosticCursor,
        CancellationToken cancellationToken) {
        string logicalPath = BuildLogicalPath(path, reference, folderPaths);
        EmailStoreItemSummary? summary = reference.Summary;
        try {
            summary = summary ?? session.ReadSummary(reference, cancellationToken);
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
                    includeEmbeddedMessageContent: EmailStoreReaderAdapter.IncludesEmbeddedContent(adapterOptions), concealedTextPolicy: adapterOptions.ConcealedTextPolicy);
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

    private static ReaderEmailStoreItemResult CreateSkippedResult(EmailStoreSession session,
        EmailStoreItemReference reference, EmailStoreItemSummary? summary, string logicalPath, Exception exception,
        IReadOnlyList<EmailDiagnostic>? openingDiagnostics, ref int diagnosticCursor) {
        var itemDiagnostics = new List<EmailDiagnostic>();
        AddNewStoreDiagnostics(session, itemDiagnostics, ref diagnosticCursor);
        itemDiagnostics.Add(EmailStoreReaderProjection.CreateSkippedDiagnostic(reference, exception));
        return new ReaderEmailStoreItemResult(
            reference, summary, logicalPath,
            Array.Empty<ReaderChunk>(), itemDiagnostics, openingDiagnostics);
    }

    private static void AddNewStoreDiagnostics(EmailStoreSession session,
        ICollection<EmailDiagnostic> target, ref int diagnosticCursor) {
        IReadOnlyList<EmailStoreDiagnostic> diagnostics = session.Diagnostics;
        while (diagnosticCursor < diagnostics.Count) {
            target.Add(EmailStoreReaderProjection.MapDiagnostic(diagnostics[diagnosticCursor++]));
        }
    }
}
