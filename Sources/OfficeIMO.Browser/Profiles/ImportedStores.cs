namespace OfficeIMO.Browser;

/// <summary>
/// Bookmarks of Firefox. The live ones are in a database Firefox keeps consistent itself, so reading uses its automatic backups
/// and a restore makes a file for its own import.
/// </summary>
internal sealed class FirefoxStore : BookmarkStore {
    internal const string Backups = "bookmarkbackups";

    internal FirefoxStore(BrowserProfile profile) : base(profile) { }

    internal override StoredBookmarks Read(BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        string folder = Profile.FileIn(Backups);
        // Names start with the date: bookmarks-2026-03-02_57_hash.jsonlz4.
        string? newest = !Directory.Exists(folder) ? null : Directory.GetFiles(folder, "bookmarks-*")
            .Where(static path => Path.GetExtension(path) is ".jsonlz4" or ".json")
            .OrderByDescending(static path => Day(path), StringComparer.Ordinal).ThenByDescending(static path => File.GetLastWriteTimeUtc(path)).FirstOrDefault();
        if (newest == null) {
            throw new FileNotFoundException(
                "Firefox hasn't made a bookmark backup in this profile yet. Make one in its library under Import and Backup, and load that file.", folder);
        }
        StoredFile file = ReadFile(newest, options, cancellationToken);
        options.Format = MozillaLz4.HasHeader(file.Content) ? BrowserBookmarkFormat.FirefoxJsonLz4 : BrowserBookmarkFormat.FirefoxJson;
        var stored = new StoredBookmarks(BookmarkReader.Read(file.Content, options, cancellationToken));
        stored.Originals.Add(file);
        stored.Bookmarks.LoadDiagnostics.Insert(0, BookmarkFindings.Diagnostic(
            $"These are the bookmarks of Firefox's automatic backup from {Day(newest)}. Later changes aren't in it.", OfficeConversionLossKind.None));
        return stored;
    }

    private static string Day(string path) {
        string name = Path.GetFileNameWithoutExtension(path);
        return name.Length >= 20 ? name.Substring(10, 10) : name;
    }

    internal override BrowserRestorePlan PlanRestore(BrowserBookmarks source, BrowserRestoreOptions options, CancellationToken cancellationToken) {
        var diagnostics = new List<OfficeDiagnostic>();
        AddSyncNotice(diagnostics, isKnown: false);
        if (options.Mode == BrowserRestoreMode.Merge) {
            return PlanHtmlImport(source, options, diagnostics,
                "In Firefox press Ctrl+Shift+O (Command+Shift+O on a Mac), choose Import and Backup, Import Bookmarks from HTML, and pick this file.", cancellationToken);
        }
        diagnostics.Add(BookmarkFindings.Diagnostic("Restoring this file in Firefox deletes all bookmarks it has now.", OfficeConversionLossKind.None));
        BrowserBookmarkChanges changes = (Current(diagnostics, cancellationToken) ?? BrowserBookmarks.Create()).ReplaceWith(source);
        BrowserBookmarkFormat format = ".json".Equals(Path.GetExtension(options.ImportFilePath), StringComparison.OrdinalIgnoreCase)
            ? BrowserBookmarkFormat.FirefoxJson : BrowserBookmarkFormat.FirefoxJsonLz4;
        return PlanImport(source, format, changes, options, diagnostics,
            "In Firefox press Ctrl+Shift+O (Command+Shift+O on a Mac), choose Import and Backup, Restore, Choose File, and pick this file.", cancellationToken);
    }
}

/// <summary>Bookmarks of Safari, which macOS protects and Safari syncs on its own.</summary>
internal sealed class SafariStore : BookmarkStore {
    internal SafariStore(BrowserProfile profile) : base(profile) { }

    internal override StoredBookmarks Read(BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        options.Format = BrowserBookmarkFormat.SafariPropertyList;
        StoredFile file = ReadFile(Profile.FileIn(BrowserProfileFolders.SafariBookmarks), options, cancellationToken);
        var stored = new StoredBookmarks(BookmarkReader.Read(file.Content, options, cancellationToken));
        if (!stored.Bookmarks.HasSyncData) stored.Originals.Add(file);
        return stored;
    }

    internal override BrowserRestorePlan PlanRestore(BrowserBookmarks source, BrowserRestoreOptions options, CancellationToken cancellationToken) {
        var diagnostics = new List<OfficeDiagnostic>();
        AddSyncNotice(diagnostics, isKnown: false);
        return PlanHtmlImport(source, options, diagnostics, "In Safari choose File, Import From, Bookmarks HTML File, and pick this file.", cancellationToken);
    }
}
