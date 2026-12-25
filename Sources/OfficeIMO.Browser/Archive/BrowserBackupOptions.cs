namespace OfficeIMO.Browser;

/// <summary>Settings for <see cref="BrowserBackup.Create"/>.</summary>
/// <remarks><see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class BrowserBackupOptions : OfficeOutputOptions {
    /// <summary>
    /// Also keeps the browser's own bookmark files, which hold fields only that browser knows. Sync data is taken out first.
    /// Defaults to true.
    /// </summary>
    public bool IncludeOriginalFiles { get; set; } = true;

    /// <summary>
    /// Also backs up visited pages and the download list, with these filters. Null, the default, leaves them out. The backup
    /// isn't encrypted, so consider <see cref="BrowserHistoryLoadOptions.RemoveQueryStrings"/>.
    /// </summary>
    /// <remarks>History can be read and exported from the backup, but not put back into a browser.</remarks>
    public BrowserHistoryLoadOptions? History { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public BrowserBackupOptions Clone() => (BrowserBackupOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new BrowserBackupOptions { IncludeOriginalFiles = IncludeOriginalFiles, History = History?.Copy() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Backup");
        if (Progress != null) throw new ArgumentException("A backup reports no progress, so Progress must stay null.", nameof(Progress));
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        History?.Snapshot();
    }

    internal static BrowserBackupOptions Snapshot(BrowserBackupOptions? options) {
        BrowserBackupOptions copy = options?.Clone() ?? new BrowserBackupOptions();
        copy.Validate();
        copy.History = copy.History?.Snapshot();
        return copy;
    }
}

/// <summary>Limits for opening a backup.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserBackupLoadOptions {
    /// <summary>Receives the report once when a load completes. It repeats the findings recorded when the backup was made.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }
    /// <summary>Maximum size of the archive. Defaults to 512 MiB.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024L * 1024L;
    /// <summary>Maximum unpacked size of all files together. Defaults to 1 GiB.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024L * 1024L;
    /// <summary>Maximum number of files. Defaults to 10,000.</summary>
    public int MaxEntryCount { get; set; } = 10_000;

    internal BrowserBackupLoadOptions Snapshot() {
        var copy = (BrowserBackupLoadOptions)MemberwiseClone();
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxExpandedBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxEntryCount, 1);
        return copy;
    }
}
