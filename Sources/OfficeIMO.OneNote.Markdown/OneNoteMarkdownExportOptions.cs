namespace OfficeIMO.OneNote.Markdown;

/// <summary>Controls semantic projection of offline OneNote models to Markdown.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
public sealed class OneNoteMarkdownExportOptions : OfficeOutputOptions {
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
    /// What to write for images and ink that <see cref="AssetUriResolver"/> does not place.
    /// <see cref="OfficeImageExportMode.Placeholder"/>, the default, writes readable text without a link.
    /// <see cref="OfficeImageExportMode.Embedded"/> and <see cref="OfficeImageExportMode.Auto"/> embed them as <c>data:</c>
    /// URIs, so the output is self-contained: PNG, JPEG, GIF, BMP and WebP images as they are, ink as SVG. The other values are
    /// rejected; write files with <see cref="AssetUriResolver"/>.
    /// </summary>
    public OfficeImageExportMode ImageExportMode { get; set; } = OfficeImageExportMode.Placeholder;

    /// <summary>
    /// Turns <c>onenote:</c> links to pages and sections included in the same export into links within the output, and
    /// gives those pages and sections anchors. Links to anything outside the export keep their <c>onenote:</c> address.
    /// Default: true.
    /// </summary>
    public bool LinkPagesWithinExport { get; set; } = true;

    /// <summary>Creates an independent copy; the asset resolver is shared.</summary>
    public OneNoteMarkdownExportOptions Clone() => (OneNoteMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNoteMarkdownExportOptions {
            IncludeConflictPages = IncludeConflictPages,
            IncludeVersionHistory = IncludeVersionHistory,
            HeadingLevel = HeadingLevel,
            MaxSectionGroupDepth = MaxSectionGroupDepth,
            MaxPageRelationshipDepth = MaxPageRelationshipDepth,
            MaxContentDepth = MaxContentDepth,
            AssetUriResolver = AssetUriResolver,
            ImageExportMode = ImageExportMode,
            LinkPagesWithinExport = LinkPagesWithinExport,
            TextMarkerTagSymbols = TextMarkerTagSymbols,
            WrittenTagSymbols = WrittenTagSymbols
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("OneNote to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (HeadingLevel < 1 || HeadingLevel > 6) throw new ArgumentOutOfRangeException(nameof(HeadingLevel), "HeadingLevel must be from 1 through 6.");
        ValidateDepth(MaxSectionGroupDepth, nameof(MaxSectionGroupDepth));
        ValidateDepth(MaxPageRelationshipDepth, nameof(MaxPageRelationshipDepth));
        ValidateDepth(MaxContentDepth, nameof(MaxContentDepth));
        if (ImageExportMode is not (OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded or OfficeImageExportMode.Placeholder)) {
            throw new ArgumentOutOfRangeException(nameof(ImageExportMode), "OneNote to Markdown embeds images or writes placeholders. Use AssetUriResolver to write image files.");
        }
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static OneNoteMarkdownExportOptions CreateEffective(OneNoteMarkdownExportOptions? options) {
        OneNoteMarkdownExportOptions effective = options?.Clone() ?? new OneNoteMarkdownExportOptions();
        effective.Validate();
        return effective;
    }

    /// <summary>Whether images and ink without a resolved address are embedded.</summary>
    internal bool EmbedsImages => ImageExportMode is OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded;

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
