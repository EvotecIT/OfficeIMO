namespace OfficeIMO.IWork;

/// <summary>Operation-level limits for template-free native Pages creation.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> (default 64 MiB) limits the encoded package and each intermediate archive.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves. Creation either writes every authored element or throws, so
/// <see cref="OfficeOutputOptions.LossPolicy"/> (default <see cref="OfficeLossPolicy.Fail"/>) has nothing to report.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkPagesSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the 64 MiB package limit.</summary>
    public IWorkPagesSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 64L * 1024 * 1024;
    }

    /// <summary>Gets or sets the maximum number of authored paragraphs, including headers/footers and image/table attachments.</summary>
    public int MaxParagraphs { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum combined body and header/footer character runs, including attachment markers.</summary>
    public int MaxTextRuns { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum UTF-16 text length across body and header/footer text, image descriptions, table names and cells, including attachment markers and body paragraph terminators.</summary>
    public int MaxTextCharacters { get; set; } = 8_000_000;
    /// <summary>Gets or sets the maximum combined custom tab stops across body paragraphs.</summary>
    public int MaxTabStops { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum number of decimal lists with authored items.</summary>
    public int MaxNumberedLists { get; set; } = 256;
    /// <summary>Gets or sets the maximum number of inline tables.</summary>
    public int MaxTables { get; set; } = 256;
    /// <summary>Gets or sets the maximum combined dense table grid positions, including unset cells.</summary>
    public int MaxTableCells { get; set; } = 262_144;
    /// <summary>Gets or sets the maximum number of inline image instances.</summary>
    public int MaxImages { get; set; } = 1024;
    /// <summary>Gets or sets the maximum combined encoded image bytes, counting each instance.</summary>
    public long MaxEncodedImageBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Gets or sets the maximum combined RGBA pixel bytes, counting each image instance.</summary>
    public long MaxDecodedImageBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Creates an independent copy.</summary>
    public IWorkPagesSaveOptions Clone() => (IWorkPagesSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (IWorkPagesSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Pages");
        if (Progress != null) throw new ArgumentException("Pages saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "Pages packages are limited to 2 GiB.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxParagraphs, nameof(MaxParagraphs));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextRuns, nameof(MaxTextRuns));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextCharacters, nameof(MaxTextCharacters));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTabStops, nameof(MaxTabStops));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxNumberedLists, nameof(MaxNumberedLists));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTables, nameof(MaxTables));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTableCells, nameof(MaxTableCells));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxImages, nameof(MaxImages));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEncodedImageBytes, nameof(MaxEncodedImageBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedImageBytes, nameof(MaxDecodedImageBytes));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static IWorkPagesSaveOptions Snapshot(IWorkPagesSaveOptions? options) {
        IWorkPagesSaveOptions copy = options?.Clone() ?? new IWorkPagesSaveOptions();
        copy.Validate();
        return copy;
    }

    internal int MaxPackageBytes => (int)MaxOutputBytes;

    internal Core.Internal.OfficeFileCommit.ConflictPolicy ConflictPolicy() =>
        Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
}
