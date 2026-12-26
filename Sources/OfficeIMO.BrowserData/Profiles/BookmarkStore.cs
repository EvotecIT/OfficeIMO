namespace OfficeIMO.BrowserData;

/// <summary>Bookmarks read from a profile, with the files a backup may keep.</summary>
internal sealed class StoredBookmarks {
    internal StoredBookmarks(BrowserBookmarks bookmarks) => Bookmarks = bookmarks;

    internal BrowserBookmarks Bookmarks { get; }

    /// <summary>Whether these are the bookmarks the browser has now, and not those of an older copy.</summary>
    internal bool IsCurrent { get; set; } = true;

    /// <summary>The allowed original files by name, without sync data.</summary>
    internal List<StoredFile> Originals { get; } = new();
}

internal sealed class StoredFile {
    internal StoredFile(string name, byte[] content, DateTimeOffset modified) => (Name, Content, Modified) = (name, content, modified);

    internal string Name { get; }
    internal byte[] Content { get; }
    internal DateTimeOffset Modified { get; }
}

/// <summary>Reads and restores the bookmarks of one browser family.</summary>
internal abstract class BookmarkStore {
    private protected BookmarkStore(BrowserProfile profile) => Profile = profile;

    internal BrowserProfile Profile { get; }

    internal static BookmarkStore For(BrowserProfile profile) => profile.Browser switch {
        BrowserKind.Firefox => new FirefoxStore(profile),
        BrowserKind.Safari => new SafariStore(profile),
        _ => new ChromiumStore(profile)
    };

    internal abstract StoredBookmarks Read(BrowserBookmarksLoadOptions options, CancellationToken cancellationToken);

    internal abstract BrowserRestorePlan PlanRestore(BrowserBookmarks source, BrowserRestoreOptions options, CancellationToken cancellationToken);

    /// <summary>Describes what a restore plan depends on, so that any change gives another text.</summary>
    private protected abstract string DescribeState(CancellationToken cancellationToken);

    private protected static StoredFile ReadFile(string path, BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        // The browser may be running, so the file is shared with it.
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        byte[] content = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        return new StoredFile(Path.GetFileName(path), content, new DateTimeOffset(File.GetLastWriteTimeUtc(path)));
    }

    /// <summary>
    /// The profile's current bookmarks for a plan that only makes an import file, or null when they can't be read. The plan then
    /// lists everything as new and says why.
    /// </summary>
    /// <param name="diagnostics">Receives what the plan has to say about them.</param>
    /// <param name="state">What the plan depends on: exactly the bookmarks returned here.</param>
    /// <param name="cancellationToken">Cancels reading them.</param>
    private protected virtual StoredBookmarks? Current(List<OfficeDiagnostic> diagnostics, out ProfileState state, CancellationToken cancellationToken) {
        state = new ProfileState(DescribeState, cancellationToken);
        StoredBookmarks? current = TryRead(diagnostics, cancellationToken);
        state.ThrowIfChanged(cancellationToken);
        return current;
    }

    private protected StoredBookmarks? TryRead(List<OfficeDiagnostic> diagnostics, CancellationToken cancellationToken) {
        try {
            StoredBookmarks current = Read(new BrowserBookmarksLoadOptions().Snapshot(), cancellationToken);
            diagnostics.AddRange(current.Bookmarks.LoadDiagnostics.Where(static diagnostic => diagnostic.LossKind == OfficeConversionLossKind.None));
            return current;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or NotSupportedException or InvalidDataException) {
            diagnostics.Add(BookmarkFindings.Diagnostic("The profile's current bookmarks couldn't be read, so everything counts as new: " + exception.Message, OfficeConversionLossKind.None));
            return null;
        }
    }

    /// <summary>
    /// A plan for an HTML file with what the profile doesn't have yet. Importing HTML only ever adds. Unless the bookmarks that can
    /// be read are the current ones, they may still hold what the user deleted since. The file then has everything, and the plan
    /// says what can end up twice.
    /// </summary>
    private protected BrowserRestorePlan PlanHtmlImport(BrowserBookmarks source, BrowserRestoreOptions options,
        List<OfficeDiagnostic> diagnostics, string nextStep, CancellationToken cancellationToken) {
        StoredBookmarks? known = null;
        ProfileState state;
        if (options.Mode == BrowserRestoreMode.Merge) known = Current(diagnostics, out state, cancellationToken);
        else state = new ProfileState(DescribeState, cancellationToken);
        BrowserBookmarks additions = BrowserBookmarks.Create();
        additions.Chromium = source.Chromium;
        BrowserBookmarkChanges changes = known is { IsCurrent: true } ? additions.Merge(source, known.Bookmarks.GetBookmarks()) : additions.ReplaceWith(source);
        if (options.Mode == BrowserRestoreMode.Merge && known is not { IsCurrent: true }) {
            var older = new HashSet<string>((known?.Bookmarks.GetBookmarks() ?? Array.Empty<BrowserBookmark>()).Select(static bookmark => BookmarkText.ComparisonKey(bookmark.Url)), StringComparer.Ordinal);
            int both = source.GetBookmarks().Count(bookmark => older.Contains(BookmarkText.ComparisonKey(bookmark.Url)));
            diagnostics.Add(BookmarkFindings.Diagnostic("What the browser has now can't be read, so the file holds all bookmarks and those it already has can end up twice."
                + (both == 0 ? string.Empty : $" An older copy in the profile has {both.ToString(CultureInfo.InvariantCulture)} of them."), OfficeConversionLossKind.None));
        }
        if (options.Mode == BrowserRestoreMode.Merge) {
            diagnostics.Add(BookmarkFindings.Diagnostic((known is { IsCurrent: true } ? "The file has only the bookmarks the browser is missing. " : string.Empty)
                + "Importing adds to the bookmarks the browser has. Don't delete those, because the file may not have them.", OfficeConversionLossKind.None));
        } else {
            diagnostics.Add(BookmarkFindings.Diagnostic(
                "Importing adds to the bookmarks the browser has. To replace them, first export them in the browser as a backup, then delete them and import this file.", OfficeConversionLossKind.None));
        }
        var findings = new BookmarkFindings();
        FormatLosses.ReportKeptRoots(source, additions, Array.Empty<BrowserBookmarkFolder>(), findings);
        diagnostics.AddRange(findings.Diagnostics);
        if (options.Mode == BrowserRestoreMode.Replace) nextStep = "Export the browser's bookmarks as a backup and delete them. " + nextStep;
        return PlanImport(state, additions, BrowserBookmarkFormat.NetscapeHtml, changes, options, diagnostics, nextStep, cancellationToken);
    }

    private protected BrowserRestorePlan PlanImport(ProfileState state, BrowserBookmarks content, BrowserBookmarkFormat format, BrowserBookmarkChanges changes,
        BrowserRestoreOptions options, List<OfficeDiagnostic> diagnostics, string nextStep, CancellationToken cancellationToken) {
        string? path = options.ImportFilePath == null ? null : Path.GetFullPath(options.ImportFilePath);
        if (path != null) {
            if (BookmarkWriter.FormatsOf(Path.GetExtension(path))?.Contains(format) != true) {
                throw new NotSupportedException(format == BrowserBookmarkFormat.NetscapeHtml
                    ? "This restore writes bookmark HTML, so ImportFilePath needs the extension .html or .htm."
                    : "Replacing Firefox bookmarks needs an ImportFilePath with the extension .json or .jsonlz4.");
            }
            if (path.StartsWith(Profile.Path + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("ImportFilePath must be outside the browser's profile.", nameof(options));
        }
        var findings = new BookmarkFindings();
        byte[] bytes = BookmarkWriter.Write(content, format, findings, cancellationToken);
        diagnostics.AddRange(findings.Diagnostics);
        // The caller may change the bookmarks before the plan is applied, but not the file made from them.
        long items = content.Nodes().LongCount();
        bool isNeeded = changes.Added.Count > 0 || changes.Removed.Count > 0 || format != BrowserBookmarkFormat.NetscapeHtml;
        string nothing = NothingToDo(changes);
        return new BrowserRestorePlan(Profile, BrowserRestoreMethod.ImportFile, changes, diagnostics, token => {
            if (path == null) {
                throw new InvalidOperationException(
                    "This browser's profile isn't written directly. Set BrowserRestoreOptions.ImportFilePath to get a file the browser can import.");
            }
            ThrowIfRefused(options, diagnostics);
            OfficeOutputBytes.Check(bytes, options);
            state.ThrowIfChanged(token);
            if (!isNeeded) return new BrowserRestoreReport(BrowserRestoreMethod.ImportFile, null, 0, diagnostics, Array.Empty<string>(), nothing);
            WritePrivate(path, bytes, options.FileConflict, token);
            return new BrowserRestoreReport(BrowserRestoreMethod.ImportFile, path, items, diagnostics, Array.Empty<string>(), nextStep);
        });
    }

    /// <summary>A replacement with nothing is allowed, but it must not look like any other.</summary>
    private protected static void AddEmptyNotice(List<OfficeDiagnostic> diagnostics, string message) =>
        diagnostics.Add(BookmarkFindings.Diagnostic("There are no bookmarks to restore. " + message, OfficeConversionLossKind.None));

    private protected static string NothingToDo(BrowserBookmarkChanges changes) =>
        changes.AlreadyPresent.Count > 0 ? "The browser already has these bookmarks." : "There are no bookmarks to restore.";

    private protected static void ThrowIfRefused(BrowserRestoreOptions options, IReadOnlyList<OfficeDiagnostic> diagnostics) {
        if (options.LossPolicy == OfficeLossPolicy.Fail)
            new OfficeConversionReport(BookmarkFindings.Format, "Browser profile", diagnostics: diagnostics).ThrowIfLoss();
    }

    /// <summary>Writes a file only its owner can read, where the system has such permissions.</summary>
    internal static void WritePrivate(string path, byte[] bytes, OfficeFileConflictPolicy conflict, CancellationToken cancellationToken) {
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(conflict, nameof(OfficeOutputOptions.FileConflict), path);
        string staged = OfficeFileCommit.StageAllBytesWithCancellation(path, bytes, cancellationToken);
        try {
            OfficeFileCommit.CommitTemporaryFileAtomically(staged, path, policy, OfficeFileCommit.UnixFileAccessPolicy.OwnerOnly);
        } finally {
            OfficeFileCommit.DeleteIfExists(staged);
        }
    }

    private protected static void AddSyncNotice(List<OfficeDiagnostic> diagnostics, bool isKnown) => diagnostics.Add(BookmarkFindings.Diagnostic(
        (isKnown ? "This profile syncs its bookmarks. " : "If the profile syncs its bookmarks, ")
        + (isKnown ? "Sync can bring removed ones back, remove restored ones, or copy the result to other devices."
            : "sync can bring removed ones back, remove restored ones, or copy the result to other devices."), OfficeConversionLossKind.None));
}
