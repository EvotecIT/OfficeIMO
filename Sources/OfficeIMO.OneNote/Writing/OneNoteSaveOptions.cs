namespace OfficeIMO.OneNote;

/// <summary>Controls native offline OneNote serialization.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits each serialized section, table of contents or package and defaults to
/// 512 MiB. <see cref="OfficeOutputOptions.FileConflict"/> applies to section, table-of-contents and package file saves; a notebook
/// directory is always published to an absent or empty directory and never overwrites files. The writer either writes the content
/// or throws, so <see cref="OfficeOutputOptions.LossPolicy"/> (default <see cref="OfficeLossPolicy.Fail"/>) has no partial output to
/// report. OneNote saves report no progress and format no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the OneNote output limit.</summary>
    public OneNoteSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = OneNoteLoadOptions.DefaultMaxInputBytes;
    }

    /// <summary>
    /// Optional namespace for reproducible generated identifiers. Use the same seed for the same logical artifact;
    /// caller-supplied and preserved identities remain unchanged. Null keeps normal random identity generation.
    /// </summary>
    public Guid? IdentitySeed { get; set; }

    /// <summary>
    /// Explicit UTC timestamp used when newly authored pages have no creation time. Required with
    /// <see cref="IdentitySeed"/> so generated metadata does not depend on the clock. Existing page times are retained.
    /// </summary>
    public DateTime? GeneratedTimestampUtc { get; set; }

    /// <summary>Hard maximum accepted for recursive writer traversal limits.</summary>
    public static int MaximumTraversalDepth => 256;

    /// <summary>Default maximum nesting depth for serializable content elements.</summary>
    public static int DefaultMaxContentDepth => OneNoteLoadOptions.DefaultMaxPropertySetDepth;

    /// <summary>Default maximum nesting depth for notebook section groups.</summary>
    public static int DefaultMaxSectionGroupDepth => OneNoteNotebookReaderOptions.DefaultMaxSectionGroupDepth;

    /// <summary>
    /// Physical encoding for generated <c>.one</c> and <c>.onetoc2</c> payloads.
    /// <see cref="OneNoteStorageFormat.Unknown"/> preserves a loaded artifact's source encoding
    /// and defaults new artifacts to <see cref="OneNoteStorageFormat.RevisionStore"/>.
    /// </summary>
    public OneNoteStorageFormat StorageFormat { get; set; } = OneNoteStorageFormat.Unknown;

    /// <summary>Maximum coordinate and pressure values written for one native ink path.</summary>
    public int MaxInkPathValues { get; set; } = OneNoteLoadOptions.DefaultMaxInkPathValues;

    /// <summary>
    /// Reads the generated artifact back and verifies page identity, order, relationships, structural content,
    /// rich-text runs, supported layout/media metadata, and binary payload resolution state before returning it.
    /// </summary>
    public bool ValidateRoundTrip { get; set; } = true;

    /// <summary>Maximum number of files emitted into a notebook directory or <c>.onepkg</c> archive.</summary>
    public int MaxPackageEntries { get; set; } = 10000;

    /// <summary>
    /// Maximum nesting depth for notebook section groups.
    /// Values must be from 1 through <see cref="MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxSectionGroupDepth { get; set; } = DefaultMaxSectionGroupDepth;

    /// <summary>
    /// Maximum nesting depth across conflict and version-history page relationships.
    /// Values must be from 1 through <see cref="MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxPageRelationshipDepth { get; set; } = OneNoteLoadOptions.DefaultMaxPageRelationshipDepth;

    /// <summary>
    /// Maximum recursive nesting depth for outlines, paragraphs, and table-cell content.
    /// Values must be from 1 through <see cref="MaximumTraversalDepth"/>.
    /// </summary>
    public int MaxContentDepth { get; set; } = DefaultMaxContentDepth;

    /// <summary>
    /// Preserves source objects, properties, and relationships that are not replaced by typed edits.
    /// This is enabled by default for sections loaded by OfficeIMO.
    /// </summary>
    public bool PreserveUnknownData { get; set; } = true;

    /// <summary>
    /// Stores attachments and pictures of at least this many bytes in the section's <c>&lt;name&gt;_onefiles</c> folder,
    /// as OneNote does for large files, instead of inside the section. Applies only when a desktop section is saved
    /// to a file path; <see langword="null"/> (the default) keeps every payload inside the section.
    /// </summary>
    public long? ExternalFileMinimumBytes { get; set; }

    /// <summary>
    /// Compression used for <c>.onepkg</c> packages. <see cref="OneNotePackageCompression.None"/> (the default) stores the
    /// files as they are; <see cref="OneNotePackageCompression.MsZip"/> compresses them as OneNote does.
    /// </summary>
    public OneNotePackageCompression PackageCompression { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public OneNoteSaveOptions Clone() => (OneNoteSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (OneNoteSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OneNote");
        if (Progress != null) throw new ArgumentException("OneNote saves report no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OneNoteStorageFormat), StorageFormat)) throw new ArgumentOutOfRangeException(nameof(StorageFormat));
        if (!Enum.IsDefined(typeof(OneNotePackageCompression), PackageCompression)) throw new ArgumentOutOfRangeException(nameof(PackageCompression));
        OneNoteWriterValidation.ValidateSectionOptions(this);
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static OneNoteSaveOptions Snapshot(OneNoteSaveOptions? options) {
        OneNoteSaveOptions copy = options?.Clone() ?? new OneNoteSaveOptions();
        copy.Validate();
        return copy;
    }

    internal Core.Internal.OfficeFileCommit.ConflictPolicy ConflictPolicy() =>
        Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
}

/// <summary>Compression of the Cabinet data in a <c>.onepkg</c> package.</summary>
public enum OneNotePackageCompression {
    /// <summary>Files are stored without compression.</summary>
    None,

    /// <summary>Files are compressed with MSZIP (Deflate in 32 KiB blocks).</summary>
    MsZip
}
