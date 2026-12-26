namespace OfficeIMO.BrowserData;

/// <summary>One profile of an installed browser.</summary>
/// <remarks>
/// A profile is read only when one of the methods here is called, and each reads only what it is named after. Passwords, cookies,
/// form data, payment cards, sessions, encryption keys and what extensions stored are never opened. The browser's settings files also
/// hold account names and tokens; only the settings in <see cref="BrowserSettingsInfo"/> and the list of extensions are taken from
/// them. A profile name that looks like an email address is replaced with the folder's name.
/// </remarks>
public sealed class BrowserProfile {
    internal BrowserProfile(BrowserKind browser, string path, string name, bool isDefault, string? version) =>
        (Browser, Path, Name, IsDefault, BrowserVersion) = (browser, path, name, isDefault, version);

    /// <summary>The browser, as far as its folder tells.</summary>
    public BrowserKind Browser { get; }

    /// <summary>Full path of the profile folder.</summary>
    public string Path { get; }

    /// <summary>The name the browser shows, or the folder's name when there is none.</summary>
    public string Name { get; }

    /// <summary>Whether the browser opens this profile by itself: the last used one in Chromium browsers, the default one in Firefox.</summary>
    public bool IsDefault { get; }

    /// <summary>Version of the browser that last used the profile, or null when its files don't say.</summary>
    public string? BrowserVersion { get; }

    /// <summary>The browser's data folder when the caller named it, and null when only the profile's folder was named.</summary>
    internal string? DataFolder { get; set; }

    /// <summary>Gets the folder a browser documents for its profiles on this operating system, or null when it has none here.</summary>
    /// <remarks>This only builds the path for the current user. It doesn't check that the folder exists and reads nothing.</remarks>
    /// <param name="browser">The browser.</param>
    public static string? GetDefaultFolder(BrowserKind browser) => BrowserProfileFolders.Default(browser);

    /// <summary>Lists the profiles in a browser's data folder, or the single profile in a profile folder.</summary>
    /// <remarks>
    /// The folder is one the caller names: a Chromium <c>User Data</c> folder, the Firefox folder with <c>profiles.ini</c>, Safari's folder,
    /// or one profile inside them. Nothing else is searched. An empty list means the folder holds no known profile.
    /// </remarks>
    /// <param name="folder">Data folder or profile folder.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    public static IReadOnlyList<BrowserProfile> Find(string folder, CancellationToken cancellationToken = default) =>
        BrowserProfileFolders.Find(folder, cancellationToken);

    /// <summary>Reads the profile's bookmarks.</summary>
    /// <remarks>
    /// This is the current state. While Firefox runs it can keep its database locked; then its newest automatic backup is read,
    /// usually from the last day it was used, and the report says which. The result has no <see cref="BrowserBookmarks.FilePath"/>, so a save can't overwrite the profile;
    /// use <see cref="PlanRestore"/> for that.
    /// </remarks>
    /// <param name="options">Limits and report callback, or null for the defaults. The format is the profile's own.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    /// <exception cref="NotSupportedException">The browser keeps the bookmarks only in an encrypted file.</exception>
    /// <exception cref="FileNotFoundException">The profile has no bookmarks yet.</exception>
    public BrowserBookmarks LoadBookmarks(BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(BrowserBookmarks.LimitOwner, options?.OnReport,
            () => BookmarkStore.For(this).Read((options ?? new BrowserBookmarksLoadOptions()).Snapshot(), cancellationToken).Bookmarks,
            static bookmarks => bookmarks.LoadDiagnostics);

    /// <summary>Opens the profile's history of visited pages and its download list.</summary>
    /// <remarks>
    /// The browser may be running, unless it locks its database, as Firefox does on Windows. Only this file and Safari's list of
    /// downloads are read. Dispose the result to delete the temporary copy it works on.
    /// </remarks>
    /// <param name="options">Filters and limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the opening.</param>
    /// <exception cref="FileNotFoundException">The profile has no history yet.</exception>
    /// <exception cref="IOException">The browser keeps the database locked, or kept changing it.</exception>
    /// <exception cref="OfficeInvalidFileException">The database is damaged.</exception>
    public BrowserHistory LoadHistory(BrowserHistoryLoadOptions? options = null, CancellationToken cancellationToken = default) {
        BrowserHistoryLoadOptions settings = (options ?? new BrowserHistoryLoadOptions()).Snapshot();
        return new BrowserHistory(Browser, OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner, () => DatabaseHistory.Open(this, settings, cancellationToken)), settings);
    }

    /// <summary>Lists the profile's extensions and themes.</summary>
    /// <remarks>
    /// The browser may be running; it can take some seconds to write a change to its files. Only the browser's list and the manifests
    /// and translations inside the profile's Extensions folder are read, never what an extension stored.
    /// </remarks>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the reading.</param>
    /// <exception cref="NotSupportedException">The browser is Safari, which documents no file with its extensions.</exception>
    /// <exception cref="FileNotFoundException">The profile has no list of extensions yet.</exception>
    /// <exception cref="OfficeInvalidFileException">The list is damaged.</exception>
    public BrowserExtensionsResult LoadExtensions(BrowserExtensionsLoadOptions? options = null, CancellationToken cancellationToken = default) {
        BrowserExtensionsLoadOptions settings = (options ?? new BrowserExtensionsLoadOptions()).Snapshot();
        return Browser switch {
            BrowserKind.Firefox => FirefoxExtensions.Read(this, settings, cancellationToken),
            BrowserKind.Safari => throw new NotSupportedException("Safari's extensions can't be listed, because macOS documents no file that holds them."),
            _ => ChromiumExtensions.Read(this, settings, cancellationToken)
        };
    }

    /// <summary>Reads the few settings in <see cref="BrowserSettingsInfo"/>, and nothing else from the browser's settings files.</summary>
    /// <remarks>
    /// The browser may be running; it can take some seconds to write a change to its files. Settings can't be put back into a browser.
    /// </remarks>
    /// <param name="options">Whether to shorten addresses, and limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the reading.</param>
    /// <exception cref="NotSupportedException">The browser is Safari, which keeps its settings outside the profile's folder.</exception>
    /// <exception cref="FileNotFoundException">The profile has no settings yet.</exception>
    /// <exception cref="OfficeInvalidFileException">The settings are damaged.</exception>
    public BrowserSettingsInfo LoadSettings(BrowserSettingsLoadOptions? options = null, CancellationToken cancellationToken = default) {
        BrowserSettingsLoadOptions settings = (options ?? new BrowserSettingsLoadOptions()).Snapshot();
        return Browser switch {
            BrowserKind.Firefox => FirefoxSettings.Read(this, settings, cancellationToken),
            BrowserKind.Safari => throw new NotSupportedException("Safari's settings can't be read, because Safari keeps them outside this folder."),
            _ => ChromiumSettings.Read(this, settings, cancellationToken)
        };
    }

    /// <summary>Works out what restoring bookmarks into this profile would change, without writing anything.</summary>
    /// <remarks>
    /// Chromium profiles are written directly while the browser is closed. For Firefox, Safari, and Chromium browsers that keep
    /// their bookmarks encrypted, the plan writes a file the browser imports itself.
    /// </remarks>
    /// <param name="bookmarks">Bookmarks from any browser, file or <see cref="BrowserBackup"/>.</param>
    /// <param name="options">Merge or replace, and where an import file goes, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the planning.</param>
    /// <exception cref="InvalidOperationException">The browser changed its bookmarks while they were read for the plan.</exception>
    public BrowserRestorePlan PlanRestore(BrowserBookmarks bookmarks, BrowserRestoreOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bookmarks);
        return BookmarkStore.For(this).PlanRestore(bookmarks, BrowserRestoreOptions.Snapshot(options), cancellationToken);
    }

    internal string FileIn(string name) => System.IO.Path.Combine(Path, name);
}
