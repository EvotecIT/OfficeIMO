namespace OfficeIMO.BrowserData;

/// <summary>Finds profiles in a folder the caller names.</summary>
internal static class BrowserProfileFolders {
    internal const string ChromiumState = "Local State", FirefoxProfiles = "profiles.ini", FirefoxInstalls = "installs.ini", SafariBookmarks = "Bookmarks.plist";
    private const long LargestStateFile = 64L * 1024L * 1024L;

    internal static string? Default(BrowserKind browser) {
        bool windows = OfficeRuntimeCompatibility.IsWindows, mac = OfficeRuntimeCompatibility.IsMacOS;
        string home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), support = Path.Combine(home, "Library", "Application Support");
        string InSystem(string onWindows, string onMac, string onLinux) => windows ? Path.Combine(local, Parts(onWindows))
            : mac ? Path.Combine(support, Parts(onMac)) : Path.Combine(home, Parts(onLinux));
        return browser switch {
            BrowserKind.Chrome => InSystem("Google/Chrome/User Data", "Google/Chrome", ".config/google-chrome"),
            BrowserKind.Edge => InSystem("Microsoft/Edge/User Data", "Microsoft Edge", ".config/microsoft-edge"),
            BrowserKind.Brave => InSystem("BraveSoftware/Brave-Browser/User Data", "BraveSoftware/Brave-Browser", ".config/BraveSoftware/Brave-Browser"),
            BrowserKind.Chromium => InSystem("Chromium/User Data", "Chromium", ".config/chromium"),
            BrowserKind.Vivaldi => InSystem("Vivaldi/User Data", "Vivaldi", ".config/vivaldi"),
            BrowserKind.Opera when windows => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), Parts("Opera Software/Opera Stable")),
            BrowserKind.Opera => InSystem(string.Empty, "com.operasoftware.Opera", ".config/opera"),
            BrowserKind.Firefox when windows => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), Parts("Mozilla/Firefox")),
            BrowserKind.Firefox => InSystem(string.Empty, "Firefox", ".mozilla/firefox"),
            BrowserKind.Safari => mac ? Path.Combine(home, "Library", "Safari") : null,
            _ => throw new ArgumentOutOfRangeException(nameof(browser))
        };
    }

    private static string Parts(string path) => path.Replace('/', Path.DirectorySeparatorChar);

    internal static IReadOnlyList<BrowserProfile> Find(string folder, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(folder);
        cancellationToken.ThrowIfCancellationRequested();
        folder = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        if (!Directory.Exists(folder)) throw new DirectoryNotFoundException($"The browser folder '{folder}' doesn't exist.");
        if (File.Exists(Path.Combine(folder, ChromiumState))) {
            IReadOnlyList<BrowserProfile> profiles = Chromium(folder, cancellationToken);
            foreach (BrowserProfile profile in profiles) profile.DataFolder = folder;
            return profiles;
        }
        if (File.Exists(Path.Combine(folder, FirefoxProfiles))) return Firefox(folder, cancellationToken);
        if (IsChromiumProfile(folder)) {
            string? data = Path.GetDirectoryName(folder);
            if (data != null && File.Exists(Path.Combine(data, ChromiumState)))
                return Chromium(data, cancellationToken).Where(profile => OfficePathIdentity.AreEquivalent(profile.Path, folder)).ToArray();
            return new[] { new BrowserProfile(ChromiumKind(folder), folder, Path.GetFileName(folder), isDefault: false, version: null) };
        }
        if (IsFirefoxProfile(folder)) {
            // Profiles usually sit in a Profiles folder next to profiles.ini.
            for (string? data = Path.GetDirectoryName(folder); data != null; data = Path.GetFileName(data) == "Profiles" ? Path.GetDirectoryName(data) : null) {
                if (File.Exists(Path.Combine(data, FirefoxProfiles)) && Firefox(data, cancellationToken)
                    .FirstOrDefault(profile => OfficePathIdentity.AreEquivalent(profile.Path, folder)) is { } listed) return new[] { listed };
            }
            return new[] { FirefoxProfile(folder, null, isDefault: false) };
        }
        return File.Exists(Path.Combine(folder, SafariBookmarks))
            ? new[] { new BrowserProfile(BrowserKind.Safari, folder, "Safari", isDefault: true, version: null) } : Array.Empty<BrowserProfile>();
    }

    private static bool IsChromiumProfile(string folder) =>
        new[] { "Preferences", ChromiumStore.Bookmarks, ChromiumStore.AccountBookmarks, ChromiumStore.EncryptedBookmarks }.Any(name => File.Exists(Path.Combine(folder, name)));

    private static bool IsFirefoxProfile(string folder) =>
        new[] { "prefs.js", "places.sqlite", "compatibility.ini" }.Any(name => File.Exists(Path.Combine(folder, name)))
        || Directory.Exists(Path.Combine(folder, FirefoxStore.Backups));

    private static BrowserKind ChromiumKind(string folder) {
        string path = folder.Replace('\\', '/') + "/";
        bool Contains(string part) => path.IndexOf(part, StringComparison.OrdinalIgnoreCase) >= 0;
        return Contains("/Google/Chrome") || Contains("/google-chrome") ? BrowserKind.Chrome
            : Contains("/Microsoft/Edge") || Contains("/Microsoft Edge") || Contains("/microsoft-edge") ? BrowserKind.Edge
            : Contains("/BraveSoftware/") ? BrowserKind.Brave
            : Contains("/Opera Software/Opera Stable/") || Contains("/com.operasoftware.Opera/") || Contains("/.config/opera/") ? BrowserKind.Opera
            : Contains("/Vivaldi/") ? BrowserKind.Vivaldi : BrowserKind.Chromium;
    }

    private static IReadOnlyList<BrowserProfile> Chromium(string data, CancellationToken cancellationToken) {
        var names = new Dictionary<string, string?>(StringComparer.Ordinal);
        string? last = null;
        // Local State also holds the profile's email address and an encryption key, so only the names are taken from it.
        string state = ReadText(Path.Combine(data, ChromiumState), cancellationToken);
        try {
            foreach (JsonMembers.Member member in Objects(JsonMembers.Read(state), "profile").SelectMany(static profile => profile.Members)) {
                if (member.Name == "last_used") last = String(member);
                if (member.Name != "info_cache" || !member.IsObject) continue;
                foreach (JsonMembers.Member profile in member.Members.Where(static entry => entry.IsObject)) {
                    foreach (JsonMembers.Member name in profile.Members.Where(static entry => entry.Name == "name")) names[profile.Name] = String(name);
                    if (!names.ContainsKey(profile.Name)) names[profile.Name] = null;
                }
            }
        } catch (InvalidDataException exception) {
            throw new OfficeInvalidFileException(BrowserBookmarks.LimitOwner, "The browser's Local State file is damaged.", exception);
        }

        string? version = Version(Path.Combine(data, "Last Version"));
        var profiles = new List<BrowserProfile>();
        // The names come from a file, so they pick among the folders that exist rather than build a path.
        foreach (string path in Directory.GetDirectories(data).OrderBy(static path => path, StringComparer.OrdinalIgnoreCase)) {
            cancellationToken.ThrowIfCancellationRequested();
            string folder = Path.GetFileName(path);
            bool listed = names.TryGetValue(folder, out string? name);
            if (!listed && (folder is "System Profile" or "Guest Profile" || !IsChromiumProfile(path))) continue;
            profiles.Add(new BrowserProfile(ChromiumKind(path), path, DisplayName(name, folder), folder == (last is { Length: > 0 } ? last : "Default"), version));
        }
        // Opera keeps its one profile in the data folder itself.
        if (profiles.Count == 0 && IsChromiumProfile(data))
            profiles.Add(new BrowserProfile(ChromiumKind(data), data, Path.GetFileName(data), isDefault: true, version));
        return profiles;
    }

    private static IEnumerable<JsonMembers.Member> Objects(IEnumerable<JsonMembers.Member> members, string name) =>
        members.Where(member => member.Name == name && member.IsObject);

    private static string? String(JsonMembers.Member member) => JsonMembers.Parse(member.Text) is { Kind: JsonDataKind.String } value ? value.GetString() : null;

    // Browsers may name a profile after its account.
    private static string DisplayName(string? name, string folder) => string.IsNullOrWhiteSpace(name) || name!.IndexOf('@') >= 0 ? folder : name;

    private static IReadOnlyList<BrowserProfile> Firefox(string data, CancellationToken cancellationToken) {
        List<IniSection> sections = Ini(Path.Combine(data, FirefoxProfiles), cancellationToken);
        // Each installation remembers its own default, in installs.ini and in the Install sections of profiles.ini.
        string installs = Path.Combine(data, FirefoxInstalls);
        IEnumerable<IniSection> installed = sections.Where(static section => section.Name.StartsWith("Install", StringComparison.Ordinal));
        if (File.Exists(installs)) installed = installed.Concat(Ini(installs, cancellationToken));
        string[] defaults = installed.Select(section => section.Value("Default")).OfType<string>().ToArray();
        IniSection[] listed = sections.Where(static section => section.Name.StartsWith("Profile", StringComparison.Ordinal) && section.Value("Path") is { Length: > 0 }).ToArray();
        bool known = listed.Any(section => defaults.Contains(section.Value("Path")));
        var profiles = new List<BrowserProfile>();
        foreach (IniSection section in listed) {
            string path = section.Value("Path")!;
            string folder;
            try {
                folder = Path.GetFullPath(section.Value("IsRelative") == "0" ? path : Path.Combine(data, path.Replace('/', Path.DirectorySeparatorChar)));
            } catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException) {
                continue;
            }
            if (Directory.Exists(folder)) profiles.Add(FirefoxProfile(folder, section.Value("Name"), known ? defaults.Contains(path) : section.Value("Default") == "1"));
        }
        return profiles;
    }

    private static BrowserProfile FirefoxProfile(string folder, string? name, bool isDefault) {
        string own = Path.GetFileName(folder);
        // Folders are named "random.name".
        int dot = own.IndexOf('.');
        string compatibility = Path.Combine(folder, "compatibility.ini");
        string? version = File.Exists(compatibility) ? Ini(compatibility, CancellationToken.None).FirstOrDefault()?.Value("LastVersion") : null;
        if (version?.IndexOf('_') is > 0 and int build) version = version.Substring(0, build);
        return new BrowserProfile(BrowserKind.Firefox, folder, DisplayName(name, dot > 0 && dot < own.Length - 1 ? own.Substring(dot + 1) : own), isDefault, version);
    }

    private static string? Version(string path) {
        if (!File.Exists(path)) return null;
        string text = ReadText(path, CancellationToken.None).Trim();
        return text.Length is > 0 and < 64 && text.All(static character => character is >= '0' and <= '9' or '.') ? text : null;
    }

    private static string ReadText(string path, CancellationToken cancellationToken) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner,
            () => Encoding.UTF8.GetString(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, LargestStateFile)).TrimStart('\uFEFF'));
    }

    private sealed class IniSection {
        private readonly Dictionary<string, string> _values = new(StringComparer.Ordinal);

        internal IniSection(string name) => Name = name;

        internal string Name { get; }

        internal string? Value(string key) => _values.TryGetValue(key, out string? value) ? value : null;

        internal void Set(string key, string value) => _values[key] = value;
    }

    private static List<IniSection> Ini(string path, CancellationToken cancellationToken) {
        var sections = new List<IniSection>();
        foreach (string text in ReadText(path, cancellationToken).Split('\n')) {
            string line = text.Trim();
            int equals = line.IndexOf('=');
            if (line.StartsWith("[", StringComparison.Ordinal) && line.EndsWith("]", StringComparison.Ordinal)) sections.Add(new IniSection(line.Substring(1, line.Length - 2)));
            else if (equals > 0 && sections.Count > 0) sections[sections.Count - 1].Set(line.Substring(0, equals), line.Substring(equals + 1));
        }
        return sections;
    }
}
