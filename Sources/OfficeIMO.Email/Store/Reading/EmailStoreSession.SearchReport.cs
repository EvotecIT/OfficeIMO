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
        foreach (EmailStoreSearchResult match in EnumerateMatches(query, progress, skipUnreadable: null, cancellationToken)) results.Add(match);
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
        CancellationToken cancellationToken = default) => EnumerateMatches(query, progress: null, skipUnreadable: null, cancellationToken);

    /// <summary>
    /// Streams matches and asks <paramref name="skipUnreadable"/> about each item whose summary cannot be read.
    /// The item is left out when it returns true; otherwise the error is thrown.
    /// </summary>
    internal IEnumerable<EmailStoreSearchResult> EnumerateMatches(EmailStoreQuery query,
        Func<EmailStoreItemReference, Exception, bool> skipUnreadable, CancellationToken cancellationToken) =>
        EnumerateMatches(query, progress: null, skipUnreadable, cancellationToken);

    private IEnumerable<EmailStoreSearchResult> EnumerateMatches(EmailStoreQuery query, SearchProgress? progress,
        Func<EmailStoreItemReference, Exception, bool>? skipUnreadable, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(query);
        ThrowIfDisposed();
        return EnumerateMatchesCore(query, progress, skipUnreadable, cancellationToken);
    }

    // Only a caller that reports the limits reads one reference beyond them.
    private IEnumerable<EmailStoreSearchResult> EnumerateMatchesCore(EmailStoreQuery query, SearchProgress? progress,
        Func<EmailStoreItemReference, Exception, bool>? skipUnreadable, CancellationToken cancellationToken) {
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
            try {
                summary = ReadSummary(reference, cancellationToken);
            } catch (Exception exception) when (skipUnreadable != null) {
                if (!skipUnreadable(reference, exception)) throw;
            }
            if (summary != null && Matches(query, summary)) {
                found++;
                yield return new EmailStoreSearchResult(reference, summary);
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
