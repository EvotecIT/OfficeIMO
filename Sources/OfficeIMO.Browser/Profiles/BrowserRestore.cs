namespace OfficeIMO.Browser;

/// <summary>What happens to the bookmarks a profile already has.</summary>
public enum BrowserRestoreMode {
    /// <summary>Keeps them and adds those that aren't there yet, as <see cref="BrowserBookmarks.Merge(BrowserBookmarks)"/> does.</summary>
    Merge,
    /// <summary>Replaces them.</summary>
    Replace
}

/// <summary>How a restore reaches the browser.</summary>
public enum BrowserRestoreMethod {
    /// <summary>The profile's bookmarks file is written while the browser is closed.</summary>
    WriteProfile,
    /// <summary>A file is written for the user to import in the browser.</summary>
    ImportFile
}

/// <summary>Settings for <see cref="BrowserProfile.PlanRestore"/>.</summary>
/// <remarks>
/// Under <see cref="OfficeLossPolicy.Fail"/> <see cref="BrowserRestorePlan.Apply"/> refuses a restore that would lose content.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to the import file. <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class BrowserRestoreOptions : OfficeOutputOptions {
    /// <summary>What happens to the bookmarks the profile already has. Defaults to <see cref="BrowserRestoreMode.Merge"/>.</summary>
    public BrowserRestoreMode Mode { get; set; }

    /// <summary>
    /// Where to write the file the user imports, for browsers whose profile isn't written directly. An HTML file, or a
    /// <c>.json</c> or <c>.jsonlz4</c> backup when replacing Firefox bookmarks.
    /// </summary>
    public string? ImportFilePath { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public BrowserRestoreOptions Clone() => (BrowserRestoreOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new BrowserRestoreOptions { Mode = Mode, ImportFilePath = ImportFilePath };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Bookmark");
        if (Progress != null) throw new ArgumentException("A restore reports no progress, so Progress must stay null.", nameof(Progress));
        if (!OfficeRuntimeCompatibility.IsDefined(Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
    }

    internal static BrowserRestoreOptions Snapshot(BrowserRestoreOptions? options) {
        BrowserRestoreOptions copy = options?.Clone() ?? new BrowserRestoreOptions();
        copy.Validate();
        return copy;
    }
}

/// <summary>What a restore would do. Nothing is written until <see cref="Apply"/>.</summary>
public sealed class BrowserRestorePlan {
    private readonly Func<CancellationToken, BrowserRestoreReport> _apply;

    internal BrowserRestorePlan(BrowserProfile profile, BrowserRestoreMethod method, BrowserBookmarkChanges changes,
        IReadOnlyList<OfficeDiagnostic> diagnostics, Func<CancellationToken, BrowserRestoreReport> apply) =>
        (Profile, Method, Changes, Diagnostics, _apply) = (profile, method, changes, diagnostics, apply);

    /// <summary>The profile the bookmarks go to.</summary>
    public BrowserProfile Profile { get; }

    /// <summary>Whether the profile is written or a file is made for the browser's own import.</summary>
    public BrowserRestoreMethod Method { get; }

    /// <summary>What the profile gains and loses, compared with the bookmarks read for this plan.</summary>
    public BrowserBookmarkChanges Changes { get; }

    /// <summary>What the browser can't hold, and what to watch out for, such as sync.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>Carries out the plan.</summary>
    /// <remarks>
    /// Writing a profile needs its browser closed and the bookmarks unchanged since the plan was made. The new file is complete
    /// before it takes the old one's place, copies of the replaced files stay next to it, and a failure puts them back.
    /// </remarks>
    /// <param name="cancellationToken">Cancels the restore before the first file changes.</param>
    /// <exception cref="InvalidOperationException">The browser is running, the profile changed after planning, or an import file is needed and no path was set.</exception>
    public BrowserRestoreReport Apply(CancellationToken cancellationToken = default) => _apply(cancellationToken);
}

/// <summary>What a restore wrote. <see cref="OfficeConversionReport.OutputPath"/> is the written file, or null when nothing had to change.</summary>
public sealed class BrowserRestoreReport : OfficeConversionReport {
    internal BrowserRestoreReport(BrowserRestoreMethod method, string? outputPath, long itemsWritten, IEnumerable<OfficeDiagnostic> diagnostics,
        IReadOnlyList<string> keptFiles, string nextStep)
        : base(BookmarkFindings.Format, method == BrowserRestoreMethod.WriteProfile ? "Browser profile" : "Import file", outputPath, itemsWritten, default, diagnostics) =>
        (Method, KeptFiles, NextStep) = (method, keptFiles, nextStep);

    /// <summary>Whether the profile was written or a file was made for the browser's own import.</summary>
    public BrowserRestoreMethod Method { get; }

    /// <summary>The profile's previous files, kept under new names in the profile folder. Delete them once the result looks right.</summary>
    public IReadOnlyList<string> KeptFiles { get; }

    /// <summary>What the user does next, in plain English: start the browser, or where to import the file.</summary>
    public string NextStep { get; }
}
