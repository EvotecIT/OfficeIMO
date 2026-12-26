namespace OfficeIMO.Email.Store;

/// <summary>An item that matched an <see cref="EmailStoreQuery"/>.</summary>
public sealed class EmailStoreSearchResult {
    internal EmailStoreSearchResult(EmailStoreItemReference reference, EmailStoreItemSummary summary,
        EmailStoreTextFields matchedFields = EmailStoreTextFields.None, string? snippet = null,
        EmailStoreSearchCheckpoint? resumeAfter = null) {
        Reference = reference;
        Summary = summary;
        MatchedFields = matchedFields;
        Snippet = snippet;
        ResumeAfter = resumeAfter;
    }

    /// <summary>Stable reference that can be passed to <see cref="EmailStore.ReadItem(EmailStoreItemReference, CancellationToken)"/>.</summary>
    public EmailStoreItemReference Reference { get; }

    /// <summary>Lightweight item summary.</summary>
    public EmailStoreItemSummary Summary { get; }

    /// <summary>Fields that contain at least one of the <see cref="EmailStoreQuery.Terms"/>, or None for a query without terms.</summary>
    public EmailStoreTextFields MatchedFields { get; }

    /// <summary>Text around the earliest match, or null for a query without terms.</summary>
    public string? Snippet { get; }

    /// <summary>
    /// Position right after this match, for a caller that uses only the first part of a result page. Set by a resumable
    /// <see cref="EmailStore.Search"/> with <see cref="EmailStoreQuery.Terms"/> or <see cref="EmailStoreQuery.Sort"/>.
    /// </summary>
    public EmailStoreSearchCheckpoint? ResumeAfter { get; }
}
