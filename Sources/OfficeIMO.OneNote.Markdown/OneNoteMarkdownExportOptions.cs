namespace OfficeIMO.OneNote.Markdown;

/// <summary>Controls semantic projection of offline OneNote models to Markdown.</summary>
public sealed class OneNoteMarkdownExportOptions {
    /// <summary>Includes conflict copies after their current page.</summary>
    public bool IncludeConflictPages { get; set; }

    /// <summary>Includes version-history snapshots after their current page.</summary>
    public bool IncludeVersionHistory { get; set; }

    /// <summary>First heading level used by a section or notebook title.</summary>
    public int HeadingLevel { get; set; } = 1;

    /// <summary>
    /// Maximum nested section-group depth projected from a notebook.
    /// Values must be from 1 through <see cref="OneNoteSaveOptions.MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxSectionGroupDepth { get; set; } = OneNoteNotebookReaderOptions.DefaultMaxSectionGroupDepth;

    /// <summary>
    /// Maximum nesting depth across included conflict and version-history page relationships.
    /// Values must be from 1 through <see cref="OneNoteSaveOptions.MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxPageRelationshipDepth { get; set; } = OneNoteLoadOptions.DefaultMaxPageRelationshipDepth;

    /// <summary>
    /// Maximum recursive nesting depth for outlines, paragraphs, and table-cell content.
    /// Values must be from 1 through <see cref="OneNoteSaveOptions.MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxContentDepth { get; set; } = OneNoteSaveOptions.DefaultMaxContentDepth;

    /// <summary>
    /// Resolves a Markdown destination for an image, attachment, recording, or ink payload.
    /// Returning <see langword="null"/> emits a readable placeholder without a link.
    /// </summary>
    public Func<OneNoteBinaryElement, string?>? AssetUriResolver { get; set; }

    /// <summary>
    /// Embeds images and ink that <see cref="AssetUriResolver"/> does not place as <c>data:</c> URIs, so the output
    /// is self-contained. Images are embedded when their content is PNG, JPEG, GIF, BMP, or WebP; ink is embedded as SVG.
    /// </summary>
    public bool EmbedImages { get; set; }

    /// <summary>
    /// Turns <c>onenote:</c> links to pages and sections included in the same export into links within the output, and
    /// gives those pages and sections anchors. Links to anything outside the export keep their <c>onenote:</c> address.
    /// Default: true.
    /// </summary>
    public bool LinkPagesWithinExport { get; set; } = true;

    /// <summary>Throws <see cref="OfficeConversionException"/> when the conversion reports loss.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Creates a validated independent snapshot for one projection operation.</summary>
    public OneNoteMarkdownExportOptions Clone() => CloneValidated();

    internal OneNoteMarkdownExportOptions CloneValidated() {
        if (HeadingLevel < 1 || HeadingLevel > 6) throw new ArgumentOutOfRangeException(nameof(HeadingLevel), "HeadingLevel must be from 1 through 6.");
        ValidateDepth(MaxSectionGroupDepth, nameof(MaxSectionGroupDepth));
        ValidateDepth(MaxPageRelationshipDepth, nameof(MaxPageRelationshipDepth));
        ValidateDepth(MaxContentDepth, nameof(MaxContentDepth));
        return new OneNoteMarkdownExportOptions {
            IncludeConflictPages = IncludeConflictPages,
            IncludeVersionHistory = IncludeVersionHistory,
            HeadingLevel = HeadingLevel,
            MaxSectionGroupDepth = MaxSectionGroupDepth,
            MaxPageRelationshipDepth = MaxPageRelationshipDepth,
            MaxContentDepth = MaxContentDepth,
            AssetUriResolver = AssetUriResolver,
            EmbedImages = EmbedImages,
            LinkPagesWithinExport = LinkPagesWithinExport,
            FailOnLoss = FailOnLoss,
            TextMarkerTagSymbols = TextMarkerTagSymbols,
            WrittenTagSymbols = WrittenTagSymbols
        };
    }

    /// <summary>
    /// Tag symbols written as text markers (<c>[ ]</c>, <c>[x]</c>, <c>[Important]</c>) instead. PDF output sets it to the
    /// symbols no available font covers.
    /// </summary>
    internal ISet<string>? TextMarkerTagSymbols { get; set; }

    /// <summary>Collects the tag symbols the projection writes, when set.</summary>
    internal ISet<string>? WrittenTagSymbols { get; set; }

    /// <summary>Link targets of the export in progress; set on the per-operation copy only.</summary>
    internal OneNoteLinkTargets? LinkTargets { get; set; }

    private static void ValidateDepth(int value, string parameterName) {
        if (value < 1 || value > OneNoteSaveOptions.MaximumTraversalDepth) {
            throw new ArgumentOutOfRangeException(
                parameterName,
                "Projection traversal depths must be between 1 and " + OneNoteSaveOptions.MaximumTraversalDepth + ".");
        }
    }
}
