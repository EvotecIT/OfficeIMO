using System.Text;
using OfficeIMO.BrowserData;
using OfficeIMO.BrowserData.Tests;

namespace OfficeIMO.Fuzzing;

/// <summary>Browser profiles and backups. A profile is a folder, so its files travel as one ZIP (see <see cref="FolderInput"/>).</summary>
internal static class BrowserTargets {
    public static IReadOnlyList<FuzzTarget> All { get; } = [
        new("browser-profile", "BrowserProfile.Find, then bookmarks, history, extensions and settings, on the SQLite, write-ahead log, JSON, mozLz4, property list and preference files of a profile",
            [], bytes => FolderInput.Open(bytes, ReadProfiles), Profiles),
        new("browser-backup", "BrowserBackup.Load, then the bookmarks and history of every profile", [], ReadBackup, Backups),
    ];

    private static void ReadProfiles(string folder) {
        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(folder);
        if (profiles.Count == 0) throw new InvalidDataException("The folder holds no profile.");
        foreach (BrowserProfile profile in profiles.Take(4)) {
            ArchiveTargets.EachStep(
                () => Present(() => _ = profile.LoadBookmarks().GetBookmarks().Count),
                () => Present(() => { using BrowserHistory history = profile.LoadHistory(); ReadHistory(history); }),
                () => Present(() => _ = profile.LoadExtensions().Extensions.Count),
                () => Present(() => _ = profile.LoadSettings()));
        }
    }

    // A profile without the file that a step needs is a normal profile.
    private static void Present(Action read) {
        try {
            read();
        } catch (FileNotFoundException exception) {
            throw new InvalidDataException("The profile has no such file.", exception);
        }
    }

    private static void ReadHistory(BrowserHistory history) {
        int visits = history.GetVisits().Count();
        _ = history.GetDownloads().Count();
        if (history.GetDailyVisits(TimeZoneInfo.Utc).Sum(static day => (long)day.VisitCount) > visits) {
            throw new InvalidOperationException("The days hold more visits than the history.");
        }
        _ = history.GetTopSites().Count;
        foreach (BrowserHistoryFormat format in Enum.GetValues<BrowserHistoryFormat>()) {
            history.SaveVisits(Stream.Null, new BrowserHistorySaveOptions { Format = format });
            history.SaveDownloads(Stream.Null, new BrowserHistorySaveOptions { Format = format });
        }
    }

    private static void ReadBackup(byte[] bytes) {
        BrowserBackup backup = BrowserBackup.Load(new MemoryStream(bytes));
        foreach (BrowserBackupProfile profile in backup.Profiles.Take(4)) {
            ArchiveTargets.EachStep(
                () => { if (profile.HasBookmarks) _ = profile.LoadBookmarks().GetBookmarks().Count; },
                () => {
                    if (!profile.HasHistory) return;
                    using BrowserHistory history = profile.LoadHistory();
                    ReadHistory(history);
                });
        }
    }

    private static readonly BrowserKind[] Kinds = [BrowserKind.Chrome, BrowserKind.Firefox, BrowserKind.Safari];

    private static string Bookmarks(string name) => Path.Combine(SeedGenerator.RepositoryRoot, "Sources", "OfficeIMO.BrowserData.Tests", "Fixtures", name);

    /// <summary>One invented profile per browser family, with its history in the database and once more in the write-ahead log.</summary>
    private static IEnumerable<(string Name, byte[] Data)> Profiles() {
        foreach (BrowserKind kind in Kinds) {
            foreach (bool logged in new[] { false, true }) {
                using var folder = new TemporaryFolder();
                using SqliteEngine engine = Fill(folder, kind, logged);
                yield return (kind + (logged ? "-wal" : string.Empty), FolderInput.Pack(Files(folder.Root)));
            }
        }
    }

    private static IEnumerable<(string Name, byte[] Data)> Backups() {
        foreach (bool original in new[] { false, true }) {
            using var folder = new TemporaryFolder();
            using var target = new TemporaryFolder();
            foreach (BrowserKind kind in Kinds) Fill(folder, kind, logged: false).Dispose();
            string path = target.At("backup.zip");
            var options = new BrowserBackupOptions { IncludeOriginalFiles = original };
            BrowserBackup.Create(Kinds.SelectMany(kind => BrowserProfile.Find(folder.At(kind.ToString()))), path, options);
            yield return ("backup-" + original, File.ReadAllBytes(path));
        }
    }

    // The engine stays open, because SQLite empties its log when the last connection closes.
    private static SqliteEngine Fill(TemporaryFolder folder, BrowserKind kind, bool logged) {
        const string manifest = "{\"manifest_version\":3,\"name\":\"__MSG_name__\",\"version\":\"1.0\",\"default_locale\":\"en\",\"permissions\":[\"tabs\",\"storage\"],\"host_permissions\":[\"https://*.example.com/*\",\"<all_urls>\"],\"content_scripts\":[{\"matches\":[\"*://example.org/*\"]}]}";
        const string id = "bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb";
        string database;
        switch (kind) {
            case BrowserKind.Firefox:
                folder.Write(kind + "/prefs.js", "// Mozilla User Preferences\nuser_pref(\"browser.startup.homepage\", \"https://example.com/|https://example.org/\");\nuser_pref(\"browser.startup.page\", 3);\n"
                    + "user_pref(\"browser.download.dir\", \"D:\\\\Files\\x09\");\nuser_pref(\"signon.rememberSignons\", false);\n/* note */ user_pref(\"network.proxy.type\", 1);\n");
                folder.Write(kind + "/extensions.json", "{\"schemaVersion\":37,\"addons\":[{\"id\":\"a@example.com\",\"type\":\"extension\",\"active\":true,\"version\":\"1.2\",\"location\":\"app-profile\","
                    + "\"defaultLocale\":{\"name\":\"Sample\",\"description\":\"Text\"},\"userPermissions\":{\"permissions\":[\"tabs\"],\"origins\":[\"https://*.example.com/*\"]},\"installDate\":1770091506123}]}");
                folder.Write(kind + "/search.json.mozlz4", MozillaLz4.Encode(Encoding.UTF8.GetBytes("{\"version\":10,\"metaData\":{\"defaultEngineId\":\"two\",\"appDefaultEngineId\":\"one\"},\"engines\":[{\"id\":\"one\",\"_name\":\"First\"},{\"id\":\"two\",\"_name\":\"Second\"}]}"), default));
                folder.Write(kind + "/bookmarkbackups/bookmarks-2026-01-02_9_abc.jsonlz4", MozillaLz4.Encode(File.ReadAllBytes(Bookmarks("firefox-backup.json")), default));
                database = "/places.sqlite";
                break;
            case BrowserKind.Safari:
                folder.Write(kind + "/Bookmarks.plist", File.ReadAllBytes(Bookmarks(logged ? "safari.plist" : "safari-binary.plist")));
                folder.Write(kind + "/Downloads.plist", HistoryFiles.SafariDownloads);
                database = "/History.db";
                break;
            default:
                folder.Write(kind + "/Local State", "{\"profile\":{\"info_cache\":{\"Default\":{\"name\":\"Person 1\"}},\"last_used\":\"Default\"}}");
                folder.Write(kind + "/Last Version", "159.0.1.2");
                folder.Write(kind + "/Default/Preferences", "{\"homepage\":\"https://example.com/\",\"homepage_is_newtabpage\":false,\"session\":{\"restore_on_startup\":4,\"startup_urls\":[\"https://example.org/\"]},"
                    + "\"download\":{\"prompt_for_download\":true,\"default_directory\":\"D:\\\\Files\"},\"credentials_enable_service\":false,\"safebrowsing\":{\"enabled\":true,\"enhanced\":false}}");
                folder.Write(kind + "/Default/Secure Preferences", "{\"extensions\":{\"settings\":{\"" + id + "\":{\"state\":1,\"location\":1,\"path\":\"" + id + "\\\\1.0_0\",\"first_install_time\":\"13414565106123456\","
                    + "\"active_permissions\":{\"api\":[\"tabs\"],\"explicit_host\":[\"https://*.example.com/*\"]},\"manifest\":" + manifest + "}}}}");
                folder.Write(kind + "/Default/Extensions/" + id + "/1.0_0/manifest.json", manifest);
                folder.Write(kind + "/Default/Extensions/" + id + "/1.0_0/_locales/en/messages.json", "{\"name\":{\"message\":\"Sample $what$\",\"placeholders\":{\"what\":{\"content\":\"extension\"}}}}");
                folder.Write(kind + "/Default/Bookmarks", File.ReadAllBytes(Bookmarks("chrome-159.json")));
                database = "/Default/History";
                break;
        }
        var engine = new SqliteEngine(folder.At(kind + database));
        engine.Run("PRAGMA page_size=512").Run("PRAGMA journal_mode=" + (logged ? "WAL" : "DELETE"));
        HistoryFiles.Fill(engine, kind);
        return engine;
    }

    private static IEnumerable<(string Name, byte[] Data)> Files(string root) => Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
        .Where(static path => !path.EndsWith("-shm", StringComparison.Ordinal))
        // The target reads the folder of the browser, so its name is dropped.
        .Select(path => (string.Join('/', Path.GetRelativePath(root, path).Split(Path.DirectorySeparatorChar).Skip(1)), SqliteEngine.Bytes(path)));
}
