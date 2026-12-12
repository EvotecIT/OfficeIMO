namespace OfficeIMO.IWork;

/// <summary>Operation-level limits for template-free native Numbers creation.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> (default 64 MiB) limits the encoded package and each intermediate archive.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves. Creation either writes every authored element or throws, so
/// <see cref="OfficeOutputOptions.LossPolicy"/> (default <see cref="OfficeLossPolicy.Fail"/>) has nothing to report.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkNumbersSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the 64 MiB package limit.</summary>
    public IWorkNumbersSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 64L * 1024 * 1024;
    }

    /// <summary>Gets or sets the maximum sheet count.</summary>
    public int MaxSheets { get; set; } = 1_024;
    /// <summary>Gets or sets the maximum combined table count.</summary>
    public int MaxTables { get; set; } = 1_024;
    /// <summary>Gets or sets the maximum combined grid positions, including unset empty cells.</summary>
    public int MaxTableCells { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum combined UTF-16 length of sheet/table names and cell text.</summary>
    public int MaxTextCharacters { get; set; } = 8_000_000;

    /// <summary>Creates an independent copy.</summary>
    public IWorkNumbersSaveOptions Clone() => (IWorkNumbersSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (IWorkNumbersSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Numbers");
        if (Progress != null) throw new ArgumentException("Numbers saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "Numbers packages are limited to 2 GiB.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSheets, nameof(MaxSheets));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTables, nameof(MaxTables));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTableCells, nameof(MaxTableCells));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTextCharacters, nameof(MaxTextCharacters));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static IWorkNumbersSaveOptions Snapshot(IWorkNumbersSaveOptions? options) {
        IWorkNumbersSaveOptions copy = options?.Clone() ?? new IWorkNumbersSaveOptions();
        copy.Validate();
        return copy;
    }

    internal int MaxPackageBytes => (int)MaxOutputBytes;

    internal Core.Internal.OfficeFileCommit.ConflictPolicy ConflictPolicy() =>
        Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
}
