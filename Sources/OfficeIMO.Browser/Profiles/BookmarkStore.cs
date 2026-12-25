namespace OfficeIMO.Browser;

/// <summary>Bookmarks read from a profile, with the files a backup may keep.</summary>
internal sealed class StoredBookmarks {
    internal StoredBookmarks(BrowserBookmarks bookmarks) => Bookmarks = bookmarks;

    internal BrowserBookmarks Bookmarks { get; }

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
    private protected BrowserBookmarks? Current(List<OfficeDiagnostic> diagnostics, CancellationToken cancellationToken) {
        try {
            BrowserBookmarks current = Read(new BrowserBookmarksLoadOptions().Snapshot(), cancellationToken).Bookmarks;
            diagnostics.AddRange(current.LoadDiagnostics.Where(static diagnostic => diagnostic.LossKind == OfficeConversionLossKind.None));
            return current;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or NotSupportedException or InvalidDataException) {
            diagnostics.Add(BookmarkFindings.Diagnostic("The profile's current bookmarks couldn't be read, so everything counts as new: " + exception.Message, OfficeConversionLossKind.None));
            return null;
        }
    }

    /// <summary>A plan for an HTML file with everything the profile doesn't have yet. Importing HTML only ever adds.</summary>
    private protected BrowserRestorePlan PlanHtmlImport(BrowserBookmarks source, BrowserRestoreOptions options, List<OfficeDiagnostic> diagnostics,
        string nextStep, CancellationToken cancellationToken) {
        BrowserBookmarks? current = Current(diagnostics, cancellationToken);
        BrowserBookmarks additions = BrowserBookmarks.Create();
        additions.Chromium = source.Chromium;
        BrowserBookmarkChanges changes = additions.Merge(source, options.Mode == BrowserRestoreMode.Merge ? current?.GetBookmarks() : null);
        if (options.Mode == BrowserRestoreMode.Replace) {
            diagnostics.Add(BookmarkFindings.Diagnostic(
                "Importing adds to the bookmarks the browser has. To replace them, delete them in the browser first.", OfficeConversionLossKind.None));
        }
        return PlanImport(additions, BrowserBookmarkFormat.NetscapeHtml, changes, options, diagnostics, nextStep, cancellationToken);
    }

    private protected BrowserRestorePlan PlanImport(BrowserBookmarks content, BrowserBookmarkFormat format, BrowserBookmarkChanges changes,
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
        return new BrowserRestorePlan(Profile, BrowserRestoreMethod.ImportFile, changes, diagnostics, token => {
            if (path == null) {
                throw new InvalidOperationException(
                    "This browser's profile isn't written directly. Set BrowserRestoreOptions.ImportFilePath to get a file the browser can import.");
            }
            ThrowIfRefused(options, diagnostics);
            bool isNeeded = changes.Added.Count > 0 || changes.Removed.Count > 0 || format != BrowserBookmarkFormat.NetscapeHtml;
            if (!isNeeded) return new BrowserRestoreReport(BrowserRestoreMethod.ImportFile, null, 0, diagnostics, Array.Empty<string>(), "The browser already has these bookmarks.");
            WritePrivate(path, OfficeOutputBytes.Check(bytes, options), options.FileConflict, token);
            return new BrowserRestoreReport(BrowserRestoreMethod.ImportFile, path, content.Nodes().LongCount(), diagnostics, Array.Empty<string>(), nextStep);
        });
    }

    private protected static void ThrowIfRefused(BrowserRestoreOptions options, IReadOnlyList<OfficeDiagnostic> diagnostics) {
        if (options.LossPolicy == OfficeLossPolicy.Fail)
            new OfficeConversionReport(BookmarkFindings.Format, "Browser profile", diagnostics: diagnostics).ThrowIfLoss();
    }

    /// <summary>Writes a file only its owner can read, where the system has such permissions.</summary>
    internal static void WritePrivate(string path, byte[] bytes, OfficeFileConflictPolicy conflict, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.WriteAllBytes(path, bytes, OfficeFileCommit.UnixFileAccessPolicy.OwnerOnly,
            OfficeFileCommit.ForSave(conflict, nameof(OfficeOutputOptions.FileConflict), path));
    }

    private protected static void AddSyncNotice(List<OfficeDiagnostic> diagnostics, bool isKnown) => diagnostics.Add(BookmarkFindings.Diagnostic(
        (isKnown ? "This profile syncs its bookmarks. " : "If the profile syncs its bookmarks, ")
        + (isKnown ? "Sync can bring removed ones back, remove restored ones, or copy the result to other devices."
            : "sync can bring removed ones back, remove restored ones, or copy the result to other devices."), OfficeConversionLossKind.None));
}
