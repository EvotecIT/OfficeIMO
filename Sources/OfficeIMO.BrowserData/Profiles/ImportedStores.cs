using System.Security.Cryptography;

namespace OfficeIMO.BrowserData;

/// <summary>
/// Bookmarks of Firefox. They are read from its database, or from its newest automatic backup when that can't be read. Only
/// Firefox can keep the database consistent, so a restore makes a file for its own import.
/// </summary>
internal sealed class FirefoxStore : BookmarkStore {
    internal const string Backups = "bookmarkbackups";

    internal FirefoxStore(BrowserProfile profile) : base(profile) { }

    // The database file changes with every visit, so only the bookmarks in it count.
    private protected override string DescribeState(CancellationToken cancellationToken) => Describe(TryRead(new List<OfficeDiagnostic>(), cancellationToken), cancellationToken);

    private static string Describe(StoredBookmarks? stored, CancellationToken cancellationToken) {
        if (stored == null) return "unreadable";
        using SHA256 algorithm = SHA256.Create();
        return stored.IsCurrent + ChromiumFormat.Hex(algorithm.ComputeHash(FirefoxBookmarkWriter.Write(stored.Bookmarks, new BookmarkFindings(), cancellationToken)));
    }

    // Reading the state apart from the bookmarks could give two different answers while Firefox starts or writes.
    private protected override StoredBookmarks? Current(List<OfficeDiagnostic> diagnostics, out ProfileState state, CancellationToken cancellationToken) {
        StoredBookmarks? current = TryRead(diagnostics, cancellationToken);
        state = new ProfileState(DescribeState, Describe(current, cancellationToken));
        return current;
    }

    /// <summary>The automatic backups, the newest first. Names start with the date: bookmarks-2026-03-02_57_hash.jsonlz4.</summary>
    private IEnumerable<string> FindBackups() {
        string folder = Profile.FileIn(Backups);
        return !Directory.Exists(folder) ? Array.Empty<string>() : Directory.GetFiles(folder, "bookmarks-*")
            .Where(static path => Path.GetExtension(path) is ".jsonlz4" or ".json")
            .OrderByDescending(static path => Day(path), StringComparer.Ordinal).ThenByDescending(static path => File.GetLastWriteTimeUtc(path))
            .ThenBy(static path => path, StringComparer.Ordinal);
    }

    internal override StoredBookmarks Read(BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        string path = Profile.FileIn(FirefoxHistory.DatabaseFile);
        if (!File.Exists(path)) return ReadBackup(options, null, cancellationToken);
        try {
            // The database also holds the history, so it is much larger than a file of bookmarks.
            using SqliteDatabase database = SqliteSnapshot.Open(path, options.MaxInputBytes > long.MaxValue / 16 ? long.MaxValue : options.MaxInputBytes * 16, cancellationToken);
            return new StoredBookmarks(FirefoxDatabaseBookmarks.Read(database, options, cancellationToken));
        } catch (Exception exception) when (exception is IOException and not OfficeLimitExceededException or InvalidDataException or NotSupportedException or UnauthorizedAccessException) {
            try {
                return ReadBackup(options, exception.Message, cancellationToken);
            } catch (FileNotFoundException) {
                // The first problem is the one to solve.
            }
            throw;
        }
    }

    private StoredBookmarks ReadBackup(BrowserBookmarksLoadOptions options, string? reason, CancellationToken cancellationToken) {
        string newest = FindBackups().FirstOrDefault() ?? throw new FileNotFoundException(
            "Firefox hasn't made a bookmark backup in this profile yet. Make one in its library under Import and Backup, and load that file.", Profile.FileIn(Backups));
        StoredFile file = ReadFile(newest, options, cancellationToken);
        options.Format = MozillaLz4.HasHeader(file.Content) ? BrowserBookmarkFormat.FirefoxJsonLz4 : BrowserBookmarkFormat.FirefoxJson;
        var stored = new StoredBookmarks(BookmarkReader.Read(file.Content, options, cancellationToken)) { IsCurrent = false };
        stored.Originals.Add(file);
        stored.Bookmarks.LoadDiagnostics.Insert(0, BookmarkFindings.Diagnostic(
            $"These are the bookmarks of Firefox's automatic backup from {Day(newest)}. Later changes aren't in it.{(reason == null ? string.Empty : " " + reason)}", OfficeConversionLossKind.None));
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
        diagnostics.Add(BookmarkFindings.Diagnostic("Restoring this file in Firefox deletes all bookmarks it has now. Make a backup in the same menu first.", OfficeConversionLossKind.None));
        if (!source.Nodes().Any()) AddEmptyNotice(diagnostics, "Restoring the file leaves Firefox without any.");
        BrowserBookmarkChanges changes = (Current(diagnostics, out ProfileState state, cancellationToken)?.Bookmarks ?? BrowserBookmarks.Create()).ReplaceWith(source);
        BrowserBookmarkFormat format = ".json".Equals(Path.GetExtension(options.ImportFilePath), StringComparison.OrdinalIgnoreCase)
            ? BrowserBookmarkFormat.FirefoxJson : BrowserBookmarkFormat.FirefoxJsonLz4;
        return PlanImport(state, source, format, changes, options, diagnostics,
            "In Firefox press Ctrl+Shift+O (Command+Shift+O on a Mac), choose Import and Backup, Restore, Choose File, and pick this file.", cancellationToken);
    }
}

/// <summary>Bookmarks of Safari, which macOS protects and Safari syncs on its own.</summary>
internal sealed class SafariStore : BookmarkStore {
    internal SafariStore(BrowserProfile profile) : base(profile) { }

    private protected override string DescribeState(CancellationToken cancellationToken) =>
        ProfileState.Describe(new[] { new ProfileFile(Profile.FileIn(BrowserProfileFolders.SafariBookmarks), isReadable: true) }, cancellationToken);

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
