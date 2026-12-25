namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    private TableQueryRows? _continuedRows;

    /// <summary>
    /// Executes a bounded typed table query using lightweight summaries only. Complete item payloads are not read.
    /// </summary>
    /// <remarks>
    /// From the second page on, the session keeps the matching rows until the last page, so further pages do not scan the
    /// store again. Each of them checks that the source is unchanged. That takes a complete read of the source for a
    /// directory or a caller's stream, and only its length and write time for a file that the session opened. A change to
    /// such a file that keeps both is noticed at the last page, which compares the complete file again.
    /// </remarks>
    public EmailStoreTablePage SearchPage(EmailStoreTableQuery query,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(query);
        ThrowIfDisposed();
        if (query.FolderId.HasValue) FolderCatalog.Get(query.FolderId.Value);
        cancellationToken.ThrowIfCancellationRequested();
        if (query.ContinuationToken != null && _continuedRows is { } kept && StringComparer.Ordinal.Equals(kept.Signature, query.Signature)) {
            if (IsUnchangedSince(kept, cancellationToken)) return ReadContinuedPage(query, kept, cancellationToken);
            _continuedRows = null;
        }
        DateTime? writeTime = GetOwnedFileWriteTime();
        string sourceFingerprint = GetDurableSourceFingerprint(cancellationToken);

        int enumerationLimit = query.MaxItemsScanned == int.MaxValue
            ? int.MaxValue
            : query.MaxItemsScanned + 1;
        var enumeration = new EmailStoreEnumerationOptions {
            FolderId = query.FolderId,
            IncludeDescendants = query.IncludeDescendants,
            IncludeAssociatedItems = query.IncludeAssociatedItems,
            IncludeOrphanedItems = query.IncludeOrphanedItems,
            MaxItems = enumerationLimit
        };
        var matches = new List<EmailStoreQueryRow>();
        int scanned = 0;
        bool scanLimitReached = false;
        using IDisposable? bulkRead = BeginBulkSummaryRead(cancellationToken);
        foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (scanned >= query.MaxItemsScanned) {
                scanLimitReached = true;
                break;
            }
            scanned++;
            var row = new EmailStoreQueryRow(reference, ReadSummary(reference, cancellationToken));
            if (query.Filter.Evaluate(row)) matches.Add(row);
        }

        matches.Sort(new QueryRowComparer(query.EffectiveSorts));
        var rows = new TableQueryRows(query.Signature, sourceFingerprint, writeTime, matches, scanned, scanLimitReached);
        EmailStoreTablePage page = CreatePage(query, rows);
        EnsureDurableSourceFingerprintUnchanged(sourceFingerprint, cancellationToken);
        if (query.ContinuationToken != null) _continuedRows = page.NextToken == null ? null : rows;
        return page;
    }

    private EmailStoreTablePage ReadContinuedPage(EmailStoreTableQuery query, TableQueryRows rows, CancellationToken cancellationToken) {
        EmailStoreTablePage page = CreatePage(query, rows);
        if (page.NextToken != null) return page;
        // The length and the write time do not show every change, so the last page compares the complete source once more.
        _continuedRows = null;
        if (rows.WriteTime.HasValue) EnsureDurableSourceFingerprintUnchanged(rows.SourceFingerprint, cancellationToken);
        return page;
    }

    private static EmailStoreTablePage CreatePage(EmailStoreTableQuery query, TableQueryRows source) {
        List<EmailStoreQueryRow> matches = source.Matches;
        int start = 0;
        if (query.ContinuationToken != null) {
            IReadOnlyList<object?> values = query.ContinuationToken.DecodeValues(query, source.SourceFingerprint);
            // The rows are in the order of the query, so those after the last row of the previous page are at the end.
            int end = matches.Count;
            while (start < end) {
                int middle = start + (end - start) / 2;
                if (CompareToContinuation(matches[middle], values, query.EffectiveSorts) > 0) end = middle;
                else start = middle + 1;
            }
        }
        int count = Math.Min(query.PageSize, matches.Count - start);
        var rows = new EmailStoreTableRow[count];
        for (int index = 0; index < count; index++) rows[index] = new EmailStoreTableRow(matches[start + index], query.Projection);
        EmailStoreContinuationToken? nextToken = start + count < matches.Count
            ? EmailStoreContinuationToken.Create(query, matches[start + count - 1], source.SourceFingerprint)
            : null;
        return new EmailStoreTablePage(
            Array.AsReadOnly(rows),
            nextToken,
            source.Scanned,
            matches.Count,
            source.ScanLimitReached,
            query.Explain());
    }

    private bool IsUnchangedSince(TableQueryRows rows, CancellationToken cancellationToken) =>
        rows.WriteTime.HasValue && _stream.Length == SourceLength && GetOwnedFileWriteTime() == rows.WriteTime ||
        StringComparer.Ordinal.Equals(GetDurableSourceFingerprint(cancellationToken), rows.SourceFingerprint);

    /// <summary>Write time of a store file that this session opened, or null for a directory or a stream of the caller.</summary>
    private DateTime? GetOwnedFileWriteTime() => _leaveOpen || _backend is MailboxDirectoryStoreSessionBackend
        ? null : EmailStoreSourceGuard.GetWriteTime(_stream);

    private static int CompareToContinuation(EmailStoreQueryRow row,
        IReadOnlyList<object?> values, IReadOnlyList<EmailStoreSort> sorts) {
        for (int index = 0; index < sorts.Count; index++) {
            int result = sorts[index].CompareValues(sorts[index].Field.Read(row), values[index]);
            if (result != 0) return result;
        }
        return 0;
    }

    /// <summary>All matching rows of one query in its order, with the state of the source they were read from.</summary>
    private sealed class TableQueryRows {
        internal TableQueryRows(string signature, string sourceFingerprint, DateTime? writeTime,
            List<EmailStoreQueryRow> matches, int scanned, bool scanLimitReached) {
            Signature = signature;
            SourceFingerprint = sourceFingerprint;
            WriteTime = writeTime;
            Matches = matches;
            Scanned = scanned;
            ScanLimitReached = scanLimitReached;
        }

        internal string Signature { get; }
        internal string SourceFingerprint { get; }
        internal DateTime? WriteTime { get; }
        internal List<EmailStoreQueryRow> Matches { get; }
        internal int Scanned { get; }
        internal bool ScanLimitReached { get; }
    }

    private sealed class QueryRowComparer : IComparer<EmailStoreQueryRow> {
        private readonly IReadOnlyList<EmailStoreSort> _sorts;

        internal QueryRowComparer(IReadOnlyList<EmailStoreSort> sorts) {
            _sorts = sorts;
        }

        public int Compare(EmailStoreQueryRow? left, EmailStoreQueryRow? right) {
            if (ReferenceEquals(left, right)) return 0;
            if (left == null) return -1;
            if (right == null) return 1;
            foreach (EmailStoreSort sort in _sorts) {
                int result = sort.Compare(left, right);
                if (result != 0) return result;
            }
            return 0;
        }
    }
}
