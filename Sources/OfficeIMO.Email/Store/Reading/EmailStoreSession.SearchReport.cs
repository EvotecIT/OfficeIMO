namespace OfficeIMO.Email.Store;

/// <summary>Summary matches and explicit completion evidence for a bounded metadata search.</summary>
public sealed class EmailStoreSearchReport {
    internal EmailStoreSearchReport(IReadOnlyList<EmailStoreSearchResult> results, int scanned, bool scanLimit, bool resultLimit) {
        Results = results; ItemsScanned = scanned; StoppedAtItemLimit = scanLimit; StoppedAtResultLimit = resultLimit;
    }
    /// <summary>Matches in enumeration order.</summary>
    public IReadOnlyList<EmailStoreSearchResult> Results { get; }
    /// <summary>References whose summaries were evaluated.</summary>
    public int ItemsScanned { get; }
    /// <summary>Whether more references existed beyond the scan budget.</summary>
    public bool StoppedAtItemLimit { get; }
    /// <summary>Whether more references existed beyond the result budget.</summary>
    public bool StoppedAtResultLimit { get; }
    /// <summary>Whether the selected enumeration was exhausted.</summary>
    public bool IsComplete => !StoppedAtItemLimit && !StoppedAtResultLimit;
}

/// <summary>A match with its summary, or an item that could not be tested because reading its summary failed.</summary>
internal readonly struct EmailStoreSearchCandidate {
    internal EmailStoreSearchCandidate(EmailStoreItemReference reference, EmailStoreItemSummary? summary = null,
        Exception? error = null) {
        Reference = reference; Summary = summary; Error = error;
    }
    internal EmailStoreItemReference Reference { get; }
    internal EmailStoreItemSummary? Summary { get; }
    internal Exception? Error { get; }
}

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Searches bounded lightweight summaries without materializing message bodies, recipients, or attachments,
    /// and reports whether the scan or result limit stopped the search. Use content search for durable resumable batches.
    /// </summary>
    /// <remarks>
    /// An item that cannot be read fails the whole search. Use <see cref="EnumerateMatches(EmailStoreQuery, CancellationToken)"/>
    /// to receive the matches found before it.
    /// </remarks>
    public EmailStoreSearchReport Search(EmailStoreQuery query, CancellationToken cancellationToken = default) {
        var progress = new SearchProgress();
        var results = new List<EmailStoreSearchResult>();
        using IDisposable? bulkRead = BeginBulkSummaryRead(cancellationToken);
        foreach (EmailStoreSearchResult match in EnumerateMatches(query, progress, cancellationToken)) results.Add(match);
        cancellationToken.ThrowIfCancellationRequested();
        return new EmailStoreSearchReport(results.AsReadOnly(), progress.ItemsScanned,
            progress.StoppedAtItemLimit, progress.StoppedAtResultLimit);
    }

    /// <summary>
    /// Streams the matches of <see cref="Search(EmailStoreQuery, CancellationToken)"/> as they are found, without collecting them.
    /// </summary>
    /// <remarks>
    /// Items are read while the result is enumerated. If an item cannot be read, the enumeration throws after every earlier
    /// match has been returned. It ends at the result or scan limit without reading further and does not report which limit
    /// ended it; use <see cref="Search(EmailStoreQuery, CancellationToken)"/> when that matters.
    /// </remarks>
    /// <param name="query">Filters and the scan and result limits.</param>
    /// <param name="cancellationToken">Cancels the enumeration.</param>
    public IEnumerable<EmailStoreSearchResult> EnumerateMatches(EmailStoreQuery query,
        CancellationToken cancellationToken = default) => EnumerateMatches(query, progress: null, cancellationToken);

    private IEnumerable<EmailStoreSearchResult> EnumerateMatches(EmailStoreQuery query, SearchProgress? progress,
        CancellationToken cancellationToken) =>
        EnumerateCandidates(query, progress, canSkip: null, cancellationToken)
            .Select(candidate => new EmailStoreSearchResult(candidate.Reference, candidate.Summary!));

    /// <summary>
    /// Streams matches together with the items whose summary cannot be read, in enumeration order. An error that
    /// <paramref name="canSkip"/> accepts is returned with its item and doesn't count as a match; any other is thrown.
    /// </summary>
    internal IEnumerable<EmailStoreSearchCandidate> EnumerateCandidates(EmailStoreQuery query,
        Func<Exception, bool> canSkip, CancellationToken cancellationToken) =>
        EnumerateCandidates(query, progress: null, canSkip, cancellationToken);

    private IEnumerable<EmailStoreSearchCandidate> EnumerateCandidates(EmailStoreQuery query, SearchProgress? progress,
        Func<Exception, bool>? canSkip, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(query);
        ThrowIfDisposed();
        return EnumerateCandidatesCore(query, progress, canSkip, cancellationToken);
    }

    // Only a caller that reports the limits reads one reference beyond them.
    private IEnumerable<EmailStoreSearchCandidate> EnumerateCandidatesCore(EmailStoreQuery query, SearchProgress? progress,
        Func<Exception, bool>? canSkip, CancellationToken cancellationToken) {
        var enumeration = new EmailStoreEnumerationOptions {
            FolderId = query.FolderId,
            IncludeDescendants = query.IncludeDescendants,
            IncludeAssociatedItems = query.IncludeAssociatedItems,
            IncludeOrphanedItems = query.IncludeOrphanedItems,
            MaxItems = query.MaxItemsScanned == int.MaxValue ? int.MaxValue : query.MaxItemsScanned + 1
        };
        int scanned = 0, found = 0;
        using var references = EnumerateItems(enumeration, cancellationToken).GetEnumerator();
        while (references.MoveNext()) {
            cancellationToken.ThrowIfCancellationRequested();
            var reference = references.Current;
            scanned++;
            if (progress != null) progress.ItemsScanned = scanned;
            EmailStoreItemSummary? summary = null;
            Exception? error = null;
            try {
                summary = ReadSummary(reference, cancellationToken);
            } catch (Exception exception) when (canSkip != null && canSkip(exception)) {
                error = exception;
            }
            if (summary == null) {
                yield return new EmailStoreSearchCandidate(reference, error: error);
            } else if (Matches(query, summary)) {
                found++;
                yield return new EmailStoreSearchCandidate(reference, summary);
            }
            if (found >= query.MaxResults) {
                if (progress != null) progress.StoppedAtResultLimit = references.MoveNext();
                yield break;
            }
            if (scanned >= query.MaxItemsScanned) {
                if (progress != null) progress.StoppedAtItemLimit = references.MoveNext();
                yield break;
            }
        }
    }

    private sealed class SearchProgress {
        internal int ItemsScanned { get; set; }
        internal bool StoppedAtItemLimit { get; set; }
        internal bool StoppedAtResultLimit { get; set; }
    }
}
