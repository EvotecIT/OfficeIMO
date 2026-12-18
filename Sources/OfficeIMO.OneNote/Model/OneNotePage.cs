namespace OfficeIMO.OneNote;

/// <summary>
/// A OneNote page, including subpage level, content, revisions, and conflict metadata.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNotePage {
    internal OneNotePagePreservationIds PreservationIds { get; } = new OneNotePagePreservationIds();

    /// <summary>Page object-space identity when available. Serialization assigns and retains an identity for a new page.</summary>
    public OneNoteExtendedGuid? Id { get; set; }

    /// <summary>Revision context identity for a historical page snapshot. Serialization assigns it when needed.</summary>
    public OneNoteExtendedGuid? RevisionContextId { get; set; }

    /// <summary>Page title.</summary>
    public string Title { get; set; } = string.Empty;

    /// <summary>Zero-based subpage nesting level.</summary>
    public int Level { get; set; }

    /// <summary>Page creation time.</summary>
    public DateTime? CreatedUtc { get; set; }

    /// <summary>Most recent page modification time.</summary>
    public DateTime? LastModifiedUtc { get; set; }

    /// <summary>Original author.</summary>
    public string? OriginalAuthor { get; set; }

    /// <summary>Most recent author.</summary>
    public string? MostRecentAuthor { get; set; }

    /// <summary>Whether this is a conflict page.</summary>
    public bool IsConflictPage { get; set; }

    /// <summary>Whether this is a version-history page.</summary>
    public bool IsVersionHistoryPage { get; set; }

    /// <summary>Whether the page is marked as deleted content.</summary>
    public bool IsDeleted { get; set; }

    internal double? WidthHalfInches { get; set; }

    /// <summary>Optional width.</summary>
    public OfficeLength? Width { get => OneNoteUnits.FromHalfInches(WidthHalfInches); set => WidthHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? HeightHalfInches { get; set; }

    /// <summary>Optional height.</summary>
    public OfficeLength? Height { get => OneNoteUnits.FromHalfInches(HeightHalfInches); set => HeightHalfInches = OneNoteUnits.ToHalfInches(value); }

    /// <summary>Named native page size, or automatic sizing when absent.</summary>
    public OneNotePageSize? PageSize { get; set; }

    /// <summary>Native page orientation.</summary>
    public OfficePageOrientation? Orientation { get; set; }

    /// <summary>Page margins and their layout origins, in half-inch units.</summary>
    public OneNotePageMargins Margins { get; } = new OneNotePageMargins();

    /// <summary>Whether the page uses right-to-left root layout.</summary>
    public bool? RightToLeft { get; set; }

    /// <summary>Whether the page is marked read-only.</summary>
    public bool? IsReadOnly { get; set; }

    /// <summary>Whether OneNote resolves collisions between freely positioned outlines.</summary>
    public bool? ResolveChildCollisions { get; set; }

    private readonly List<OneNoteOutline> _outlines = new List<OneNoteOutline>();
    /// <summary>Page-level outlines in source order.</summary>
    public IReadOnlyList<OneNoteOutline> Outlines => _outlines;
    internal List<OneNoteOutline> OutlineList => _outlines;

    /// <summary>Adds an item to <see cref="Outlines"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="outline">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Outline")]
    public OneNoteOutline AddOutline(OneNoteOutline outline, int? index = null) => OneNoteChildList.Add(_outlines, outline, index, nameof(outline));
    /// <summary>Removes an item from <see cref="Outlines"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveOutline(OneNoteOutline outline) => OneNoteChildList.Remove(_outlines, outline, nameof(outline));

    private readonly List<OneNoteElement> _directContent = new List<OneNoteElement>();
    /// <summary>Content placed directly on the page outside outlines.</summary>
    public IReadOnlyList<OneNoteElement> DirectContent => _directContent;
    internal List<OneNoteElement> DirectContentList => _directContent;

    /// <summary>Adds an item to <see cref="DirectContent"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="directContent">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("DirectContent")]
    public OneNoteElement AddDirectContent(OneNoteElement directContent, int? index = null) => OneNoteChildList.Add(_directContent, directContent, index, nameof(directContent));
    /// <summary>Removes an item from <see cref="DirectContent"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveDirectContent(OneNoteElement directContent) => OneNoteChildList.Remove(_directContent, directContent, nameof(directContent));

    private readonly List<OneNotePage> _conflictPages = new List<OneNotePage>();
    /// <summary>Conflict pages associated with this page.</summary>
    public IReadOnlyList<OneNotePage> ConflictPages => _conflictPages;
    internal List<OneNotePage> ConflictPageList => _conflictPages;

    /// <summary>Adds an item to <see cref="ConflictPages"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="conflictPage">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("ConflictPage")]
    public OneNotePage AddConflictPage(OneNotePage conflictPage, int? index = null) => OneNoteChildList.Add(_conflictPages, conflictPage, index, nameof(conflictPage));
    /// <summary>Removes an item from <see cref="ConflictPages"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveConflictPage(OneNotePage conflictPage) => OneNoteChildList.Remove(_conflictPages, conflictPage, nameof(conflictPage));

    /// <summary>Version-history snapshots associated with this page.</summary>
    public IReadOnlyList<OneNotePage> VersionHistory => VersionHistoryList;

    internal List<OneNotePage> VersionHistoryList { get; } = new List<OneNotePage>();

    /// <summary>Revision metadata associated with the page object space.</summary>
    public IReadOnlyList<OneNoteRevision> Revisions => RevisionList;

    internal List<OneNoteRevision> RevisionList { get; } = new List<OneNoteRevision>();

    /// <summary>Opaque page objects preserved for loss-aware writing.</summary>
    public IReadOnlyList<OneNoteOpaqueObject> UnknownObjects => UnknownObjectList;

    internal List<OneNoteOpaqueObject> UnknownObjectList { get; } = new List<OneNoteOpaqueObject>();

    /// <summary>Diagnostics produced while loading the page.</summary>
    public IReadOnlyList<OneNoteDiagnostic> Diagnostics => DiagnosticList;

    internal List<OneNoteDiagnostic> DiagnosticList { get; } = new List<OneNoteDiagnostic>();
}

/// <summary>Native OneNote page-size identifiers.</summary>
public enum OneNotePageSize {
    /// <summary>The page automatically grows to fit its content.</summary>
    Auto = 0,
    /// <summary>U.S. statement, 5.5 by 8.5 inches.</summary>
    Statement = 1,
    /// <summary>ANSI letter, 8.5 by 11 inches.</summary>
    Letter = 2,
    /// <summary>ANSI tabloid, 11 by 17 inches.</summary>
    Tabloid = 3,
    /// <summary>U.S. legal, 8.5 by 14 inches.</summary>
    Legal = 4,
    /// <summary>ISO A3.</summary>
    A3 = 5,
    /// <summary>ISO A4.</summary>
    A4 = 6,
    /// <summary>ISO A5.</summary>
    A5 = 7,
    /// <summary>ISO A6.</summary>
    A6 = 8,
    /// <summary>JIS B4.</summary>
    B4 = 9,
    /// <summary>JIS B5.</summary>
    B5 = 10,
    /// <summary>JIS B6.</summary>
    B6 = 11,
    /// <summary>Japanese postcard.</summary>
    JapanesePostcard = 12,
    /// <summary>Index card, 3 by 5 inches.</summary>
    IndexCard = 13,
    /// <summary>Billfold, 3.75 by 6.75 inches.</summary>
    Billfold = 14,
    /// <summary>Caller-defined width and height.</summary>
    Custom = 15
}

/// <summary>Page margins and margin origins in OneNote half-inch units.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNotePageMargins {
    internal double? LeftHalfInches { get; set; }

    /// <summary>Left margin width.</summary>
    public OfficeLength? Left { get => OneNoteUnits.FromHalfInches(LeftHalfInches); set => LeftHalfInches = OneNoteUnits.ToHalfInches(value); }
    internal double? RightHalfInches { get; set; }

    /// <summary>Right margin width.</summary>
    public OfficeLength? Right { get => OneNoteUnits.FromHalfInches(RightHalfInches); set => RightHalfInches = OneNoteUnits.ToHalfInches(value); }
    internal double? TopHalfInches { get; set; }

    /// <summary>Top margin width.</summary>
    public OfficeLength? Top { get => OneNoteUnits.FromHalfInches(TopHalfInches); set => TopHalfInches = OneNoteUnits.ToHalfInches(value); }
    internal double? BottomHalfInches { get; set; }

    /// <summary>Bottom margin width.</summary>
    public OfficeLength? Bottom { get => OneNoteUnits.FromHalfInches(BottomHalfInches); set => BottomHalfInches = OneNoteUnits.ToHalfInches(value); }
    internal double? OriginXHalfInches { get; set; }

    /// <summary>Horizontal margin origin.</summary>
    public OfficeLength? OriginX { get => OneNoteUnits.FromHalfInches(OriginXHalfInches); set => OriginXHalfInches = OneNoteUnits.ToHalfInches(value); }
    internal double? OriginYHalfInches { get; set; }

    /// <summary>Vertical margin origin.</summary>
    public OfficeLength? OriginY { get => OneNoteUnits.FromHalfInches(OriginYHalfInches); set => OriginYHalfInches = OneNoteUnits.ToHalfInches(value); }
}

internal sealed class OneNotePagePreservationIds {
    /// <summary>The page metadata's management GUID, which native <c>onenote:</c> links use as <c>page-id</c> (MS-ONE 2.3.47).</summary>
    internal Guid? HyperlinkId { get; set; }
    internal OneNoteExtendedGuid? ManifestId { get; set; }
    internal OneNoteExtendedGuid? MetadataId { get; set; }
    internal OneNoteExtendedGuid? RevisionMetadataId { get; set; }
    internal OneNoteExtendedGuid? PageNodeId { get; set; }
    internal OneNoteExtendedGuid? TitleNodeId { get; set; }
    internal OneNoteExtendedGuid? TitleOutlineId { get; set; }
    internal OneNoteExtendedGuid? TitleElementId { get; set; }
    internal OneNoteExtendedGuid? TitleTextId { get; set; }
    internal OneNoteExtendedGuid? VersionProxyId { get; set; }
}

/// <summary>
/// Author metadata attached to a page or content object.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteAuthor {
    /// <summary>Display name.</summary>
    public string? Name { get; set; }

    /// <summary>Native author-object identity. Serialization assigns and retains it for new author metadata.</summary>
    public OneNoteExtendedGuid? ObjectId { get; set; }
}
