namespace OfficeIMO.OneNote;

public sealed partial class OneNoteSection {
    internal OneNoteSectionHistory? History { get; set; }

    /// <summary>
    /// Lists the revisions of a page's content that the loaded file still retains, in the order they were committed.
    /// The revision that produced the page's current content has <see cref="OneNoteRevision.IsCurrent"/> set.
    /// A section that was not loaded from a file has no retained revisions.
    /// </summary>
    public IReadOnlyList<OneNoteRevision> GetPageRevisions(OneNotePage page) {
        ArgumentNullException.ThrowIfNull(page);
        if (History == null || page.Id == null) return Array.Empty<OneNoteRevision>();
        OneNoteExtendedGuid? current = page.Revisions.LastOrDefault(revision => revision.IsCurrent)?.Id;
        return History.GetRevisions(page)
            .Select(revision => OneNoteSemanticMapper.MapRevision(revision, current != null && revision.Id.Equals(current)))
            .ToList()
            .AsReadOnly();
    }

    /// <summary>
    /// Reads a page as it was at <paramref name="revision"/>, one of the revisions <see cref="GetPageRevisions"/> returns.
    /// The result is a separate copy with that revision's content and metadata; conflict pages and version history are not
    /// included. A revision whose content is encrypted, or that no longer holds the page, cannot be read.
    /// </summary>
    public OneNotePage LoadPageRevision(OneNotePage page, OneNoteRevision revision) {
        ArgumentNullException.ThrowIfNull(page);
        ArgumentNullException.ThrowIfNull(revision);
        if (History == null || page.Id == null) {
            throw new InvalidOperationException("Earlier revisions are available only for pages of a section loaded from a file.");
        }
        OneNoteRevisionManifest manifest = History.GetRevisions(page).FirstOrDefault(item => item.Id.Equals(revision.Id))
            ?? throw new ArgumentException("The revision does not belong to this page.", nameof(revision));
        return History.Load(page, manifest) ?? throw new OneNoteFormatException(
            "ONENOTE_PAGE_REVISION_UNAVAILABLE",
            "The selected revision does not contain a readable page.");
    }
}

/// <summary>Keeps the revision data of a loaded section so earlier page revisions can be read later.</summary>
internal sealed class OneNoteSectionHistory {
    private readonly OneNoteObjectSpaceMaterializer _materializer;
    private readonly OneNoteLoadOptions _options;

    internal OneNoteSectionHistory(OneNoteObjectSpaceMaterializer materializer, OneNoteLoadOptions options) {
        _materializer = materializer;
        _options = options;
    }

    internal IEnumerable<OneNoteRevisionManifest> GetRevisions(OneNotePage page) {
        OneNoteExtendedGuid? context = page.RevisionContextId;
        return _materializer.GetRevisions(page.Id!)
            .Where(revision => context == null ? revision.ContextId == null : context.Equals(revision.ContextId));
    }

    internal OneNotePage? Load(OneNotePage page, OneNoteRevisionManifest revision) =>
        OneNoteSemanticMapper.MapPageRevision(_materializer, revision, page.RevisionContextId, _options);
}
