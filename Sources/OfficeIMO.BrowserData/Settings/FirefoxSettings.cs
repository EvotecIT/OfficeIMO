namespace OfficeIMO.BrowserData;

/// <summary>Reads the allowed settings of a Firefox profile from "prefs.js" and "search.json.mozlz4".</summary>
internal static class FirefoxSettings {
    private const string FileName = "prefs.js", SearchFile = "search.json.mozlz4";
    private const string HomePage = "browser.startup.homepage", StartupChoice = "browser.startup.page", DownloadPlace = "browser.download.folderList",
        DownloadFolder = "browser.download.dir", SavesWithoutAsking = "browser.download.useDownloadDir", DisplayLanguage = "intl.locale.requested",
        PageLanguages = "intl.accept_languages", Passwords = "signon.rememberSignons", Forms = "browser.formfill.enable",
        Phishing = "browser.safebrowsing.phishing.enabled", Malware = "browser.safebrowsing.malware.enabled", SyncAccount = "services.sync.username";
    private const long CustomFolder = 2;

    private static readonly HashSet<string> Allowed = new(StringComparer.Ordinal) {
        HomePage, StartupChoice, DownloadPlace, DownloadFolder, SavesWithoutAsking, DisplayLanguage, PageLanguages, Passwords, Forms, Phishing, Malware
    };

    internal static BrowserSettingsInfo Read(BrowserProfile profile, BrowserSettingsLoadOptions options, CancellationToken cancellationToken) {
        string text = StoredText.Read(profile.FileIn(FileName), options.MaxInputBytes, cancellationToken)
            ?? throw new FileNotFoundException("The profile has no settings yet.", profile.FileIn(FileName));
        var findings = new StoredFindings(SettingValues.Format);
        var values = new SettingValues(options, findings);
        // Of the account's name only whether there is one is kept.
        FirefoxPreferences stored = FirefoxPreferences.Parse(text, Allowed, SyncAccount);
        if (stored.IsDamaged) findings.Add("A part of the settings file is damaged, so some settings may be missing", FileName);
        if (stored.HasMarker == null) values.Damaged(SyncAccount);
        var settings = new BrowserSettingsInfo(profile) {
            // Firefox separates several home pages with a bar.
            HomePages = Text(HomePage) is { } pages ? values.Addresses(pages.Split('|'), wereJoined: true) : null,
            Startup = Startup(),
            DownloadFolder = Whole(DownloadPlace) == CustomFolder ? StoredText.Display(Text(DownloadFolder), SettingValues.LongestPath) : null,
            AsksWhereToSave = !Flag(SavesWithoutAsking),
            DisplayLanguage = Text(DisplayLanguage) is { } languages ? SettingValues.Languages(languages).FirstOrDefault() : null,
            PageLanguages = Text(PageLanguages) is { } preferred && SettingValues.Languages(preferred) is { Count: > 0 } known ? known : null,
            SavesPasswords = Flag(Passwords),
            SavesFormData = Flag(Forms),
            // Firefox itself takes a missing name as "not set up". After damage it could be missing for another reason.
            IsSyncOn = stored.HasMarker == false && stored.IsDamaged ? null : stored.HasMarker,
            IsSafeBrowsingOn = SafeBrowsing(),
            SearchEngine = SearchEngine(profile, options, findings, cancellationToken)
        };
        settings.Diagnostics = findings.ToArray();
        return settings;

        BrowserStartup? Startup() {
            long? value = Whole(StartupChoice);
            BrowserStartup? startup = value switch { 0 => BrowserStartup.BlankPage, 1 => BrowserStartup.HomePage, 3 => BrowserStartup.LastSession, _ => null };
            if (value != null && startup == null) values.Damaged(StartupChoice);
            return startup;
        }

        // The browser's settings page turns both on or off together.
        bool? SafeBrowsing() {
            bool? phishing = Flag(Phishing), malware = Flag(Malware);
            return phishing == false || malware == false ? false : phishing == true && malware == true ? true : null;
        }

        string? Text(string name) => Value(name, stored.Text(name));
        bool? Flag(string name) => Value(name, stored.Flag(name));
        long? Whole(string name) => Value(name, stored.Whole(name));
        T? Value<T>(string name, T? value) {
            if (value == null && stored.Has(name)) values.Damaged(name);
            return value;
        }
    }

    private static string? SearchEngine(BrowserProfile profile, BrowserSettingsLoadOptions options, StoredFindings findings, CancellationToken cancellationToken) {
        try {
            if (StoredText.ReadBytes(profile.FileIn(SearchFile), options.MaxInputBytes, cancellationToken) is not { } bytes) return null;
            StoredObject file = StoredObject.Parse(StoredText.Decode(MozillaLz4.Decode(bytes, options.MaxInputBytes, cancellationToken)));
            StoredObject? choice = file.Object("metaData");
            string? id = choice?.Text("defaultEngineId") is { Length: > 0 } chosen ? chosen : choice?.Text("appDefaultEngineId");
            // Older versions store the name itself.
            if (string.IsNullOrEmpty(id)) return StoredText.Display(choice?.Text("current"));
            foreach (JsonMembers.Member item in file.Items("engines") ?? Array.Empty<JsonMembers.Member>()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (StoredObject.From(item) is { } engine && engine.Text("id") == id) return StoredText.Display(engine.Text("_name"));
            }
            return null;
        } catch (Exception exception) when (exception is InvalidDataException or IOException and not OfficeLimitExceededException or UnauthorizedAccessException) {
            findings.Add($"The profile's {SearchFile} file couldn't be read, so the search engine is missing", SearchFile);
            return null;
        }
    }
}

/// <summary>
/// The lines <c>user_pref("name", value);</c> of Firefox's settings file. Only the values of the names a caller allows are kept; the
/// others are passed over.
/// </summary>
internal sealed class FirefoxPreferences {
    private const string Call = "user_pref";

    private readonly Dictionary<string, string> _values = new(StringComparer.Ordinal);
    private readonly string _text;
    private int _position;

    private FirefoxPreferences(string text) => _text = text;

    /// <summary>Whether a part of the file couldn't be understood.</summary>
    internal bool IsDamaged { get; private set; }

    /// <summary>Whether the marker setting has a text, or null when its value is something else.</summary>
    internal bool? HasMarker { get; private set; } = false;

    internal static FirefoxPreferences Parse(string text, HashSet<string> allowed, string marker) {
        var preferences = new FirefoxPreferences(text);
        preferences.Read(allowed, marker);
        return preferences;
    }

    internal bool Has(string name) => _values.ContainsKey(name);

    internal string? Text(string name) => _values.TryGetValue(name, out string? value) && value[0] is '"' or '\'' ? Unescape(value) : null;

    internal bool? Flag(string name) => _values.TryGetValue(name, out string? value) ? value == "true" ? true : value == "false" ? false : null : null;

    internal long? Whole(string name) => _values.TryGetValue(name, out string? value) && int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int number) ? number : null;

    private void Read(HashSet<string> allowed, string marker) {
        while (Space()) {
            if (ReadLine(allowed, marker)) continue;
            IsDamaged = true;
            // Firefox goes on after the next semicolon too.
            while (_position < _text.Length && _text[_position] != ';') {
                if (_text[_position] is not ('"' or '\'') || !Token(out _, out _)) _position++;
            }
            _position++;
        }
    }

    private bool ReadLine(HashSet<string> allowed, string marker) {
        if (string.CompareOrdinal(_text, _position, Call, 0, Call.Length) != 0) return false;
        _position += Call.Length;
        if (!Skip('(') || !Space() || _text[_position] is not ('"' or '\'') || !Token(out int start, out int end)) return false;
        string name = Unescape(_text.Substring(start, end - start));
        if (!Skip(',') || !Space() || !Token(out start, out end) || !Skip(')') || !Skip(';')) return false;
        // The last line for a name counts, as in Firefox.
        if (allowed.Contains(name)) _values[name] = _text.Substring(start, end - start);
        else if (name == marker) HasMarker = _text[start] is '"' or '\'' ? end - start > 2 : null;
        return true;
    }

    /// <summary>Finds the next string, number or word without copying it.</summary>
    private bool Token(out int start, out int end) {
        start = _position;
        if (_text[_position] is '"' or '\'') {
            for (int index = _position + 1; index < _text.Length; index++) {
                if (_text[index] == '\\') index++;
                else if (_text[index] == _text[start]) {
                    end = _position = index + 1;
                    return true;
                }
            }
            // A string without an end takes the rest of the file with it.
            end = _position = _text.Length;
            return false;
        }
        while (_position < _text.Length && _text[_position] is >= '0' and <= '9' or >= 'a' and <= 'z' or '-' or '+') _position++;
        end = _position;
        return end > start;
    }

    private bool Skip(char expected) {
        if (!Space() || _text[_position] != expected) return false;
        _position++;
        return true;
    }

    /// <summary>Goes past spaces and comments. False at the end of the file.</summary>
    private bool Space() {
        while (_position < _text.Length) {
            if (_text[_position] is ' ' or '\t' or '\r' or '\n' or '\v' or '\f') _position++;
            else if (_text[_position] == '#' || string.CompareOrdinal(_text, _position, "//", 0, 2) == 0) {
                int line = _text.IndexOfAny(new[] { '\r', '\n' }, _position);
                _position = line < 0 ? _text.Length : line;
            } else if (string.CompareOrdinal(_text, _position, "/*", 0, 2) == 0) {
                int close = _text.IndexOf("*/", _position + 2, StringComparison.Ordinal);
                _position = close < 0 ? _text.Length : close + 2;
            } else return true;
        }
        return false;
    }

    private static string Unescape(string literal) {
        if (literal.IndexOf('\\') < 0) return literal.Substring(1, literal.Length - 2);
        var text = new StringBuilder(literal.Length);
        for (int index = 1; index < literal.Length - 1; index++) {
            if (literal[index] != '\\') {
                text.Append(literal[index]);
                continue;
            }
            char escape = literal[++index];
            int digits = escape == 'x' ? 2 : escape == 'u' ? 4 : 0;
            if (digits > 0 && index + digits < literal.Length - 1
                && int.TryParse(literal.Substring(index + 1, digits), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int code)) {
                text.Append((char)code);
                index += digits;
            } else text.Append(escape switch { 'n' => '\n', 'r' => '\r', _ => escape });
        }
        return text.ToString();
    }
}
