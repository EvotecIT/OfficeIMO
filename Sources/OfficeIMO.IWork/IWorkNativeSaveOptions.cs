namespace OfficeIMO.IWork;

/// <summary>Operation limits and explicit cache acceptance for saving a loaded native iWork snapshot.</summary>
/// <remarks>
/// An edited save keeps native previews and other visual caches without refreshing them. The default
/// <see cref="OfficeOutputOptions.LossPolicy"/> of <see cref="OfficeLossPolicy.Fail"/> refuses such a save;
/// <see cref="OfficeLossPolicy.Report"/> accepts it and the save report marks the cache boundary as unassessed. Unchanged saves
/// preserve existing caches under either policy. <see cref="OfficeOutputOptions.MaxOutputBytes"/> (default 64 MiB) limits both the
/// sum of captured entry bytes and the encoded package, each separately. <see cref="OfficeOutputOptions.FileConflict"/> applies to
/// path saves.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkNativeSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the 64 MiB package limit.</summary>
    public IWorkNativeSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 64L * 1024 * 1024;
    }

    /// <summary>Gets or sets the combined decompressed bytes of archives changed by this operation.</summary>
    public int MaxEditedArchiveBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Gets or sets the number of distinct edited source records permitted in one save.</summary>
    public int MaxEditedRecords { get; set; } = 1_024;

    /// <summary>Creates an independent copy.</summary>
    public IWorkNativeSaveOptions Clone() => (IWorkNativeSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (IWorkNativeSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("iWork");
        if (Progress != null) throw new ArgumentException("iWork saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "iWork packages are limited to 2 GiB.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEditedArchiveBytes, nameof(MaxEditedArchiveBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEditedRecords, nameof(MaxEditedRecords));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static IWorkNativeSaveOptions Snapshot(IWorkNativeSaveOptions? options) {
        IWorkNativeSaveOptions copy = options?.Clone() ?? new IWorkNativeSaveOptions();
        copy.Validate();
        return copy;
    }

    internal int MaxPackageBytes => (int)MaxOutputBytes;

    internal Core.Internal.OfficeFileCommit.ConflictPolicy ConflictPolicy() =>
        Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
}
