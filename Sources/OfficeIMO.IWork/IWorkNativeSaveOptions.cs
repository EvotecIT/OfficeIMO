namespace OfficeIMO.IWork;

/// <summary>Operation limits and explicit cache acceptance for saving a loaded native iWork snapshot.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IWorkNativeSaveOptions {
    /// <summary>Gets or sets the maximum sum of captured file-entry bytes and the maximum encoded ZIP length, each applied separately.</summary>
    public int MaxPackageBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Gets or sets the combined decompressed bytes of archives changed by this operation.</summary>
    public int MaxEditedArchiveBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Gets or sets the number of distinct edited source records permitted in one save.</summary>
    public int MaxEditedRecords { get; set; } = 1_024;
    /// <summary>Gets or sets explicit acceptance that edited packages retain native previews and other visual caches without refreshing them.</summary>
    /// <remarks>Every edited save requires this acceptance and reports the cache boundary as unassessed.
    /// Unchanged saves preserve existing caches and do not require it.</remarks>
    public bool AllowUnassessedVisualCaches { get; set; }

    internal IWorkNativeSaveOptions Snapshot() {
        var copy = new IWorkNativeSaveOptions { MaxPackageBytes = MaxPackageBytes,
            MaxEditedArchiveBytes = MaxEditedArchiveBytes, MaxEditedRecords = MaxEditedRecords,
            AllowUnassessedVisualCaches = AllowUnassessedVisualCaches };
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxPackageBytes, nameof(MaxPackageBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxEditedArchiveBytes, nameof(MaxEditedArchiveBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxEditedRecords, nameof(MaxEditedRecords));
        return copy;
    }
}
