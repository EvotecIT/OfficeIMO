namespace OfficeIMO.IWork;

/// <summary>Operation-level limits for native Keynote creation.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> (default 64 MiB) limits the encoded package and each intermediate archive.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves. Creation either writes every authored element or throws, so
/// <see cref="OfficeOutputOptions.LossPolicy"/> (default <see cref="OfficeLossPolicy.Fail"/>) has nothing to report.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkKeynoteSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the 64 MiB package limit.</summary>
    public IWorkKeynoteSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 64L * 1024 * 1024;
    }

    /// <summary>Gets or sets the maximum number of slides in one output.</summary>
    public int MaxSlides { get; set; } = 4096;
    /// <summary>Gets or sets the maximum number of text boxes across the presentation.</summary>
    public int MaxTextBoxes { get; set; } = 16_384;
    /// <summary>Gets or sets the maximum combined number of retained character runs across all text boxes.</summary>
    public int MaxTextRuns { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum combined text length in UTF-16 code units across text boxes, table names and table cells, before native paragraph terminators.</summary>
    public int MaxTextCharacters { get; set; } = 8_000_000;
    /// <summary>Gets or sets the maximum number of image instances across all slides.</summary>
    public int MaxImages { get; set; } = 4096;
    /// <summary>Gets or sets the maximum number of tables across all slides.</summary>
    public int MaxTables { get; set; } = 1024;
    /// <summary>Gets or sets the maximum combined table grid positions, including unset empty cells.</summary>
    public int MaxTableCells { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum combined encoded image bytes, counting each instance.</summary>
    public long MaxEncodedImageBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Gets or sets the maximum combined RGBA pixel bytes, counting each image instance.</summary>
    public long MaxDecodedImageBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Creates an independent copy.</summary>
    public IWorkKeynoteSaveOptions Clone() => (IWorkKeynoteSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (IWorkKeynoteSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Keynote");
        if (Progress != null) throw new ArgumentException("Keynote saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "Keynote packages are limited to 2 GiB.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSlides, nameof(MaxSlides));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextBoxes, nameof(MaxTextBoxes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextRuns, nameof(MaxTextRuns));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextCharacters, nameof(MaxTextCharacters));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxImages, nameof(MaxImages));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTables, nameof(MaxTables));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTableCells, nameof(MaxTableCells));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEncodedImageBytes, nameof(MaxEncodedImageBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedImageBytes, nameof(MaxDecodedImageBytes));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static IWorkKeynoteSaveOptions Snapshot(IWorkKeynoteSaveOptions? options) {
        IWorkKeynoteSaveOptions copy = options?.Clone() ?? new IWorkKeynoteSaveOptions();
        copy.Validate();
        return copy;
    }

    internal int MaxPackageBytes => (int)MaxOutputBytes;

    internal Core.Internal.OfficeFileCommit.ConflictPolicy ConflictPolicy() =>
        Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
}
