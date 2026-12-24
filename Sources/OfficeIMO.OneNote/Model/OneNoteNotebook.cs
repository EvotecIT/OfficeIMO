namespace OfficeIMO.OneNote;

/// <summary>
/// A OneNote notebook with ordered section groups and sections.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class OneNoteNotebook : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.OneNote;

    internal OneNoteNotebook() { }

    internal OneNoteExtendedGuid? TableOfContentsRootObjectId { get; set; }
    internal bool IsRootTableOfContentsComplete { get; private set; } = true;

    /// <summary>
    /// Whether the notebook was created in memory or its source hierarchy and section contents were loaded.
    /// Metadata-only reads, unread source members, and excluded source groups make this false.
    /// </summary>
    public bool IsContentComplete { get; private set; } = true;

    internal void MarkContentIncomplete(OneNoteSectionGroup? group = null, bool entriesOmitted = false) {
        IsContentComplete = false;
        if (group != null) group.IsContentComplete = false;
        else if (entriesOmitted) IsRootTableOfContentsComplete = false;
    }

    /// <summary>Notebook identity when available. Serialization assigns and retains an identity for a new notebook.</summary>
    public Guid? Id { get; set; }

    /// <summary>Lists the notebook's current pages in native table-of-contents order, with each page's section and display path.</summary>
    public IReadOnlyList<OneNotePageReference> GetPageReferences(int maxSectionGroupDepth = OneNoteLoadOptions.DefaultMaxSectionGroupDepth) =>
        OneNotePageTraversal.Flatten(this, maxSectionGroupDepth);

    /// <summary>Notebook display name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Source folder or package path.</summary>
    public string? SourcePath { get; set; }

    /// <summary>Physical encoding of the loaded root <c>.onetoc2</c>, or unknown for a new notebook.</summary>
    public OneNoteStorageFormat TableOfContentsStorageFormat { get; internal set; }

    /// <summary>Notebook color, when present.</summary>
    public OfficeColor? Color { get => _color; set => _color = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _color;

    /// <summary>Whether the notebook enables version history.</summary>
    public bool? HistoryEnabled { get; set; }

    /// <summary>Top-level section groups in notebook order. Use <see cref="AddSectionGroup"/> and <see cref="RemoveSectionGroup"/> to change them.</summary>
    public IReadOnlyList<OneNoteSectionGroup> SectionGroups => SectionGroupList;

    /// <summary>Top-level sections in notebook order. Use <see cref="AddSection"/> and <see cref="RemoveSection"/> to change them.</summary>
    public IReadOnlyList<OneNoteSection> Sections => SectionList;

    /// <summary>Opaque notebook objects preserved for loss-aware writing.</summary>
    public IReadOnlyList<OneNoteOpaqueObject> UnknownObjects => UnknownObjectList;

    /// <summary>Diagnostics produced while loading the notebook.</summary>
    public IReadOnlyList<OneNoteDiagnostic> Diagnostics => DiagnosticList;

    internal List<OneNoteSectionGroup> SectionGroupList { get; } = new List<OneNoteSectionGroup>();
    internal List<OneNoteSection> SectionList { get; } = new List<OneNoteSection>();
    internal List<OneNoteOpaqueObject> UnknownObjectList { get; } = new List<OneNoteOpaqueObject>();
    internal List<OneNoteDiagnostic> DiagnosticList { get; } = new List<OneNoteDiagnostic>();

    /// <summary>Appends a top-level section and returns it.</summary>
    public OneNoteSection AddSection(OneNoteSection section) {
        ArgumentNullException.ThrowIfNull(section);
        SectionList.Add(section);
        return section;
    }

    /// <summary>Removes a top-level section. Returns false when the section is not in the notebook.</summary>
    public bool RemoveSection(OneNoteSection section) => SectionList.Remove(section);

    /// <summary>Appends a top-level section group and returns it.</summary>
    public OneNoteSectionGroup AddSectionGroup(OneNoteSectionGroup group) {
        ArgumentNullException.ThrowIfNull(group);
        SectionGroupList.Add(group);
        return group;
    }

    /// <summary>Removes a top-level section group. Returns false when the group is not in the notebook.</summary>
    public bool RemoveSectionGroup(OneNoteSectionGroup group) => SectionGroupList.Remove(group);
}

/// <summary>
/// A nested section-group folder in a OneNote notebook.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteSectionGroup {
    internal OneNoteExtendedGuid? TableOfContentsRootObjectId { get; set; }
    internal bool IsContentComplete { get; set; } = true;

    /// <summary>
    /// Relative navigation order among sibling sections and section groups when loaded from or written to a notebook TOC.
    /// Items without an explicit order follow ordered items in their collection order.
    /// </summary>
    public uint? TableOfContentsOrder { get; set; }

    /// <summary>Section-group identity when available. Serialization assigns and retains an identity for a new group.</summary>
    public Guid? Id { get; set; }

    /// <summary>Section-group display name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Relative folder path inside the notebook.</summary>
    public string? RelativePath { get; set; }

    /// <summary>Physical encoding of the loaded group <c>.onetoc2</c>, or unknown for a new group.</summary>
    public OneNoteStorageFormat TableOfContentsStorageFormat { get; internal set; }

    /// <summary>Whether this group represents OneNote's recycle bin.</summary>
    public bool IsRecycleBin { get; set; }

    /// <summary>Nested section groups in display order. Use <see cref="AddSectionGroup"/> and <see cref="RemoveSectionGroup"/> to change them.</summary>
    public IReadOnlyList<OneNoteSectionGroup> SectionGroups => SectionGroupList;

    /// <summary>Sections in display order. Use <see cref="AddSection"/> and <see cref="RemoveSection"/> to change them.</summary>
    public IReadOnlyList<OneNoteSection> Sections => SectionList;

    /// <summary>Opaque section-group data preserved for loss-aware writing.</summary>
    public IReadOnlyList<OneNoteOpaqueObject> UnknownObjects => UnknownObjectList;

    internal List<OneNoteSectionGroup> SectionGroupList { get; } = new List<OneNoteSectionGroup>();
    internal List<OneNoteSection> SectionList { get; } = new List<OneNoteSection>();
    internal List<OneNoteOpaqueObject> UnknownObjectList { get; } = new List<OneNoteOpaqueObject>();

    /// <summary>Appends a section to this group and returns it.</summary>
    public OneNoteSection AddSection(OneNoteSection section) {
        ArgumentNullException.ThrowIfNull(section);
        SectionList.Add(section);
        return section;
    }

    /// <summary>Removes a section from this group. Returns false when the section is not in the group.</summary>
    public bool RemoveSection(OneNoteSection section) => SectionList.Remove(section);

    /// <summary>Appends a nested section group and returns it.</summary>
    public OneNoteSectionGroup AddSectionGroup(OneNoteSectionGroup group) {
        ArgumentNullException.ThrowIfNull(group);
        SectionGroupList.Add(group);
        return group;
    }

    /// <summary>Removes a nested section group. Returns false when the group is not in this group.</summary>
    public bool RemoveSectionGroup(OneNoteSectionGroup group) => SectionGroupList.Remove(group);
}

/// <summary>
/// A OneNote section and its ordered pages.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class OneNoteSection : IDisposable {
    internal OneNoteSectionPreservationState? PreservationState { get; set; }

    /// <summary>Whether this section contains loaded pages or was created in memory. An unread TOC placeholder is incomplete, and so is a section whose pages lost unreadable or repeated content.</summary>
    public bool IsContentComplete { get; internal set; } = true;

    /// <summary>
    /// Relative navigation order among sibling sections and section groups when loaded from or written to a notebook TOC.
    /// Items without an explicit order follow ordered items in their collection order.
    /// </summary>
    public uint? TableOfContentsOrder { get; set; }

    /// <summary>Section identity when available. Serialization assigns and retains an identity for a new section.</summary>
    public Guid? Id { get; set; }

    /// <summary>Lists the section's current pages in section order.</summary>
    public IReadOnlyList<OneNotePageReference> GetPageReferences() => OneNotePageTraversal.Flatten(this);

    /// <summary>Section display name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Source <c>.one</c> path or package entry.</summary>
    public string? SourcePath { get; set; }

    /// <summary>Physical encoding of the loaded section, or unknown for a newly created section.</summary>
    public OneNoteStorageFormat StorageFormat { get; internal set; }

    /// <summary>Section color, when present.</summary>
    public OfficeColor? Color { get => _color; set => _color = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _color;

    /// <summary>
    /// Sensitivity label metadata (the LabelInfo XML) of a section protected by a label that does not encrypt it, or null.
    /// Saving writes a section without the label, so the writer refuses a section that still has this value; set it to
    /// null to save the content without the label.
    /// </summary>
    public string? SensitivityLabelInfo { get; set; }

    /// <summary>
    /// Ordered top-level pages and subpages. Use <see cref="AddPage"/> and <see cref="RemovePage"/> to change them.
    /// </summary>
    public IReadOnlyList<OneNotePage> Pages => PageList;

    /// <summary>Revision metadata associated with the section object space.</summary>
    public IReadOnlyList<OneNoteRevision> Revisions => RevisionList;

    /// <summary>Opaque section objects preserved for loss-aware writing.</summary>
    public IReadOnlyList<OneNoteOpaqueObject> UnknownObjects => UnknownObjectList;

    /// <summary>Diagnostics produced while loading the section.</summary>
    public IReadOnlyList<OneNoteDiagnostic> Diagnostics => DiagnosticList;

    internal List<OneNotePage> PageList { get; } = new List<OneNotePage>();
    internal List<OneNoteRevision> RevisionList { get; } = new List<OneNoteRevision>();
    internal List<OneNoteOpaqueObject> UnknownObjectList { get; } = new List<OneNoteOpaqueObject>();
    internal List<OneNoteDiagnostic> DiagnosticList { get; } = new List<OneNoteDiagnostic>();

    /// <summary>Adds a page or subpage at the end, or at <paramref name="index"/>, and returns it. A subpage follows its parent and uses a higher <see cref="OneNotePage.Level"/>.</summary>
    /// <param name="page">The page to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    public OneNotePage AddPage(OneNotePage page, int? index = null) => OneNoteChildList.Add(PageList, page, index, nameof(page));

    /// <summary>Removes a page. Returns false when the page is not in the section.</summary>
    public bool RemovePage(OneNotePage page) => PageList.Remove(page);

}

/// <summary>
/// Revision identity and provenance for an object space.
/// </summary>
public sealed class OneNoteRevision {
    /// <summary>Revision identifier.</summary>
    public OneNoteExtendedGuid? Id { get; set; }

    /// <summary>Base revision identifier, when declared.</summary>
    public OneNoteExtendedGuid? BaseRevisionId { get; set; }

    /// <summary>Revision creation time, when available.</summary>
    public DateTime? CreatedUtc { get; set; }

    /// <summary>Author associated with the revision.</summary>
    public string? Author { get; set; }

    /// <summary>Whether this revision contributes to the current materialized state.</summary>
    public bool IsCurrent { get; set; }

    /// <summary>Whether this revision represents version-history content.</summary>
    public bool IsVersionHistory { get; set; }

    /// <summary>Opaque revision data preserved for loss-aware writing.</summary>
    public IReadOnlyList<OneNoteOpaqueObject> UnknownObjects => UnknownObjectList;

    internal List<OneNoteOpaqueObject> UnknownObjectList { get; } = new List<OneNoteOpaqueObject>();
}
