namespace OfficeIMO.Email.Store;

/// <summary>One page of matches, what was read to find them and where to continue.</summary>
public sealed class EmailStoreSearchReport {
    internal EmailStoreSearchReport(IReadOnlyList<EmailStoreSearchResult> results, IReadOnlyList<EmailDiagnostic> diagnostics,
        int itemsScanned, int itemsSkipped, bool stoppedAtItemLimit, bool stoppedAtResultLimit,
        EmailStoreSearchCheckpoint? nextCheckpoint, int? totalMatches = null) {
        Results = results;
        Diagnostics = diagnostics;
        ItemsScanned = itemsScanned;
        ItemsSkipped = itemsSkipped;
        StoppedAtItemLimit = stoppedAtItemLimit;
        StoppedAtResultLimit = stoppedAtResultLimit;
        NextCheckpoint = nextCheckpoint;
        TotalMatches = totalMatches;
    }

    /// <summary>Matches in store order, or in the order of <see cref="EmailStoreQuery.Sort"/>.</summary>
    public IReadOnlyList<EmailStoreSearchResult> Results { get; }

    /// <summary>
    /// Items that were skipped because they could not be read, and the information <c>EMAIL_STORE_SEARCH_NOT_RESUMABLE</c> when
    /// the page ended at a limit and cannot be continued. Diagnostics from opening stay on the store.
    /// </summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    /// <summary>Items read for this page. A sorted query counts every item it read to establish the order.</summary>
    public int ItemsScanned { get; }

    /// <summary>Items among <see cref="ItemsScanned"/> that could not be read and were skipped.</summary>
    public int ItemsSkipped { get; }

    /// <summary>
    /// All matches among the items read by a sorted query, including those of earlier and later pages.
    /// Null for a query in store order, which stops reading at the end of the page.
    /// </summary>
    public int? TotalMatches { get; }

    /// <summary>Whether items remained unread because <see cref="EmailStoreQuery.MaxItemsScanned"/> was reached.</summary>
    public bool StoppedAtItemLimit { get; }

    /// <summary>Whether the page ended at <see cref="EmailStoreQuery.MaxResults"/> with items or matches left.</summary>
    public bool StoppedAtResultLimit { get; }

    /// <summary>
    /// Value for <see cref="EmailStoreQuery.ContinueFrom"/> that returns the next page. Null when there is no next page, and
    /// for a query without <see cref="EmailStoreQuery.Resumable"/>. <see cref="IsComplete"/> tells the two apart.
    /// </summary>
    /// <remarks>A sorted query cannot continue past its <see cref="EmailStoreQuery.MaxItemsScanned"/>, because items beyond it have no place in the order.</remarks>
    public EmailStoreSearchCheckpoint? NextCheckpoint { get; }

    /// <summary>Whether every selected item was read and every match returned by this page or an earlier one.</summary>
    public bool IsComplete => !StoppedAtItemLimit && !StoppedAtResultLimit;
}
