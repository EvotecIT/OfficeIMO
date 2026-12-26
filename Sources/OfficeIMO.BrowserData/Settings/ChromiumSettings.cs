namespace OfficeIMO.BrowserData;

/// <summary>Reads the allowed settings of a Chromium profile. A setting that isn't named here isn't read.</summary>
internal static class ChromiumSettings {
    internal static BrowserSettingsInfo Read(BrowserProfile profile, BrowserSettingsLoadOptions options, CancellationToken cancellationToken) {
        var findings = new StoredFindings(SettingValues.Format);
        ChromiumPreferences preferences = ChromiumPreferences.Open(profile, options.MaxInputBytes, findings, cancellationToken);
        var values = new SettingValues(options, findings);
        var settings = new BrowserSettingsInfo(profile) {
            HomePages = Value("homepage", member => StoredObject.Text(member) is { } page ? values.Addresses(new[] { page }) : null),
            IsHomePageNewTab = Flag("homepage_is_newtabpage"),
            Startup = Value("session.restore_on_startup", Startup),
            StartupPages = Value("session.startup_urls", member => member.IsArray ? values.Addresses(member.Items.Select(StoredObject.Text)) : null),
            SearchEngine = Text("default_search_provider_data.template_url_data.short_name"),
            DownloadFolder = Text("download.default_directory", SettingValues.LongestPath),
            AsksWhereToSave = Flag("download.prompt_for_download"),
            PageLanguages = Languages("intl.selected_languages") ?? Languages("intl.accept_languages"),
            SavesPasswords = Flag("credentials_enable_service"),
            SavesFormData = Flag("autofill.profile_enabled"),
            // An account can also sync while this is off, so only true says something.
            IsSyncOn = Flag("sync.has_setup_completed") == true ? true : null,
            IsSafeBrowsingOn = profile.Browser == BrowserKind.Edge ? null : Flag("safebrowsing.enabled")
        };
        if (profile.DataFolder != null) settings.DisplayLanguage = DisplayLanguage(profile.DataFolder, options, findings, cancellationToken);
        settings.Diagnostics = findings.ToArray();
        return settings;

        T? Value<T>(string path, Func<JsonMembers.Member, T?> read) {
            if (!preferences.TryGet(path, out JsonMembers.Member member)) return default;
            T? value;
            try {
                value = read(member);
            } catch (InvalidDataException) {
                value = default;
            }
            if (value == null) values.Damaged(path);
            return value;
        }

        bool? Flag(string path) => Value(path, StoredObject.Flag);

        string? Text(string path, int maximum = 200) => Value(path, member => StoredObject.Text(member) is { } text ? StoredText.Display(text, maximum) ?? string.Empty : null) is { Length: > 0 } text ? text : null;

        IReadOnlyList<string>? Languages(string path) => Value(path, member => StoredObject.Text(member) is { } text ? SettingValues.Languages(text) : null) is { Count: > 0 } languages ? languages : null;
    }

    // SessionStartupPref::PrefValue.
    private static BrowserStartup? Startup(JsonMembers.Member member) => StoredObject.Whole(member) switch {
        1 => BrowserStartup.LastSession,
        4 => BrowserStartup.Pages,
        5 => BrowserStartup.NewTab,
        6 => BrowserStartup.LastSessionAndPages,
        _ => null
    };

    private static string? DisplayLanguage(string dataFolder, BrowserSettingsLoadOptions options, StoredFindings findings, CancellationToken cancellationToken) {
        const string file = BrowserProfileFolders.ChromiumState;
        try {
            string? text = StoredText.Read(Path.Combine(dataFolder, file), options.MaxInputBytes, cancellationToken) is { } json ? StoredObject.Parse(json).Object("intl")?.Text("app_locale") : null;
            return text == null ? null : SettingValues.Languages(text).FirstOrDefault();
        } catch (Exception exception) when (exception is InvalidDataException or IOException and not OfficeLimitExceededException or UnauthorizedAccessException) {
            findings.Add($"The browser's {file} file couldn't be read, so the display language is missing", file);
            return null;
        }
    }
}

/// <summary>Cleans the values both browser families store in their own way.</summary>
internal sealed class SettingValues {
    internal const string Format = "Browser settings";
    internal const int LongestPath = 1000;
    private const int LongestAddress = 100_000, MostItems = 1000;

    private readonly bool _removesQueries;
    private readonly StoredFindings _findings;

    internal SettingValues(BrowserSettingsLoadOptions options, StoredFindings findings) => (_removesQueries, _findings) = (options.RemoveQueryStrings, findings);

    /// <param name="name">The setting's name, which this library knows. The value isn't quoted.</param>
    internal void Damaged(string name) => _findings.Add($"The stored value of {name} isn't one this library knows, so it is missing", name);

    internal IReadOnlyList<string> Addresses(IEnumerable<string?> addresses) {
        var kept = new List<string>();
        foreach (string? address in addresses) {
            if (address != null && address.Length > LongestAddress || kept.Count == MostItems) {
                _findings.Add("An address is too long or one of too many, so it is missing");
                if (kept.Count == MostItems) break;
            } else if (StoredText.Display(address, LongestAddress) is { } text) kept.Add(_removesQueries ? Shorten(text) : text);
        }
        return kept;
    }

    private static string Shorten(string address) {
        address = HistoryAddress.WithoutQuery(address);
        if (address.IndexOf("://", StringComparison.Ordinal) >= 0) return address;
        // Unlike in the history, a person can type a page here without "https://", and with a user name.
        int path = address.IndexOf('/');
        return address.Substring(address.LastIndexOf('@', path < 0 ? address.Length - 1 : path) + 1);
    }

    /// <summary>The language tags in a comma separated list. Anything else in it is left out.</summary>
    internal static IReadOnlyList<string> Languages(string text) => text.Split(',').Select(static part => part.Trim())
        .Where(static part => part.Length is > 0 and <= 35 && part.All(static character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '-' or '_'))
        .Take(100).ToArray();
}
