using OfficeIMO.OneNote;

namespace OfficeIMO.Reader.OneNote;

/// <summary>Options for offline OneNote ingestion.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderOneNoteOptions {
    /// <summary>
    /// Allows a <c>.onetoc2</c> path to load sibling section and nested table-of-contents files.
    /// Disable this for isolated-file ingestion. Direct OneNote registration retains the compatibility default.
    /// </summary>
    public bool AllowTableOfContentsSiblingFileReads { get; set; } = true;

    /// <summary>Native OneNote parser limits, notebook hierarchy and package-expansion settings.</summary>
    public OneNoteLoadOptions LoadOptions { get; set; } = new OneNoteLoadOptions();

    /// <summary>
    /// Includes bounded image and embedded-file bytes in rich document results.
    /// Asset metadata is emitted regardless of this setting.
    /// </summary>
    public bool IncludeAssetPayloads { get; set; }

    /// <summary>Includes conflict-page snapshots in chunks, pages, assets, and links.</summary>
    public bool IncludeConflictPages { get; set; }

    /// <summary>Includes version-history snapshots in chunks, pages, assets, and links.</summary>
    public bool IncludeVersionHistory { get; set; }
}
