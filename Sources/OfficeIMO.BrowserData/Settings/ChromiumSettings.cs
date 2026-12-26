namespace OfficeIMO.BrowserData;

/// <summary>Reads the allowed settings of a Chromium profile. A setting that isn't named here isn't read.</summary>
internal static class ChromiumSettings {
    internal static BrowserSettingsInfo Read(BrowserProfile profile, BrowserSettingsLoadOptions options, CancellationToken cancellationToken) {
        var findings = new StoredFindings(SettingValues.Format);
        ChromiumPreferences preferences = ChromiumPreferences.Open(profile, options.MaxInputBytes, findings, cancellationToken);
        var values = new SettingValues(options, findings);
        var settings = new BrowserSettingsInfo(profile) {
            HomePages = Pages("homepage", static member => StoredObject.Text(member) is { } page ? new[] { page } : null),
            IsHomePageNewTab = Flag("homepage_is_newtabpage"),
            Startup = Value("session.restore_on_startup", Startup),
            StartupPages = Pages("session.startup_urls", static member => member.IsArray ? member.Items.Select(StoredObject.Text).ToArray() : null),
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

        IReadOnlyList<string>? Pages(string path, Func<JsonMembers.Member, string?[]?> read) => Value(path, read) is { } pages ? values.Addresses(pages) : null;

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

    /// <summary>The addresses without user names and passwords, or null when all of them had to be left out for that.</summary>
    internal IReadOnlyList<string>? Addresses(IReadOnlyList<string?> addresses, bool wereJoined = false) {
        const string withheld = "An address that could hold a password is left out";
        // A bar in a password looks like one between two addresses, so its first half could be in the address before.
        // The "@" can be anywhere in an address, so all of it counts here, also when it's too long to be returned.
        if (wereJoined && addresses.Skip(1).Select(static address => StoredText.Display(address, address?.Length ?? 0)).OfType<string>()
                .Any(static text => PageAddress.HasAt(text) && PageAddress.WithoutPassword(text, out _) != text)) {
            _findings.Add(withheld);
            return null;
        }
        bool isAnyWithheld = false;
        var kept = new List<string>();
        foreach (string? address in addresses) {
            if (address != null && address.Length > LongestAddress || kept.Count == MostItems) {
                _findings.Add("An address is too long or one of too many, so it is missing");
                if (kept.Count == MostItems) break;
            } else if (StoredText.Display(address, LongestAddress) is { } text) {
                if (PageAddress.WithoutPassword(text, out bool isShortened) is not { } safe) {
                    isAnyWithheld = true;
                    _findings.Add(withheld);
                    continue;
                }
                int query = _removesQueries ? safe.IndexOfAny(new[] { '?', '#' }) : -1;
                if (isShortened && !_removesQueries) _findings.Add("The query string of an address could hold a password, so it is left out");
                kept.Add(query < 0 ? safe : safe.Substring(0, query));
            }
        }
        return kept.Count == 0 && isAnyWithheld ? null : kept;
    }

    /// <summary>The language tags in a comma separated list. Anything else in it is left out.</summary>
    internal static IReadOnlyList<string> Languages(string text) => text.Split(',').Select(static part => part.Trim())
        .Where(static part => part.Length is > 0 and <= 35 && part.All(static character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '-' or '_'))
        .Take(100).ToArray();
}
