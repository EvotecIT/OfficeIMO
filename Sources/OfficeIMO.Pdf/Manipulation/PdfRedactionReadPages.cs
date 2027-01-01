namespace OfficeIMO.Pdf;

/// <summary>
/// What redactions have read of the pages of one file, so that another redaction of the same bytes reads only its own pages.
/// </summary>
/// <remarks>
/// The check of a redaction fills a new record from the bytes that were written and never starts from the record of the
/// source. The checked file becomes the document, and the next redaction plans from that record. Pages below an area are
/// left out: what an edit adds to them can need more than the limits for the next read allow.
/// </remarks>
internal sealed class PdfRedactionReadPages {
    private const string TextOnly = "";
    // Pages are read in parallel, and each writes only its own slot.
    private string?[]? _pages;

    /// <summary>True when every text of the page was read and has a readable mapping.</summary>
    internal bool HasReadableText(int pageIndex) => Get(pageIndex) is not null;

    /// <summary>The identity of the whole page, when nothing on it was left out.</summary>
    internal string? GetIdentity(int pageIndex) => Get(pageIndex) is { Length: > 0 } identity ? identity : null;

    internal void AddReadableText(int pageIndex, int pageCount) {
        string?[] pages = GetPages(pageCount);
        Interlocked.CompareExchange(ref pages[pageIndex], TextOnly, null);
    }

    internal void AddIdentity(int pageIndex, int pageCount, string identity) => Volatile.Write(ref GetPages(pageCount)[pageIndex], identity);

    private string? Get(int pageIndex) => Volatile.Read(ref _pages) is { } pages ? Volatile.Read(ref pages[pageIndex]) : null;

    private string?[] GetPages(int pageCount) =>
        Volatile.Read(ref _pages) ?? Interlocked.CompareExchange(ref _pages, new string?[pageCount], null) ?? _pages!;
}
