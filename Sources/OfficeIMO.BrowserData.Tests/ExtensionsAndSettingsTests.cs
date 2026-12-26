using System.Collections;
using System.Globalization;
using System.Reflection;

namespace OfficeIMO.BrowserData.Tests;

/// <summary>Profiles invented from the names in Chromium's and Firefox's public source. No browser of this machine is looked at.</summary>
public sealed class ExtensionsAndSettingsTests {
    private const string Marker = "MARKER", Store = "https://clients2.google.com/service/update2/crx", EdgeStore = "https://edge.microsoft.com/extensionwebstorebase/v1/crx";
    // Not JSON, so a reader that looks at such a value fails.
    private const string Unread = "[" + Marker + "-not-json]";

    private static string Id(char letter) => new(letter, 32);

    private static BrowserProfile Profile(TemporaryFolder folder, string path) => Assert.Single(BrowserProfile.Find(folder.At(path)));

    /// <summary>A profile with a list of extensions, in the file Chrome uses on Windows.</summary>
    private static BrowserProfile Chromium(TemporaryFolder folder, params string[] entries) {
        folder.Write("Google/Chrome/User Data/Default/Preferences", "{}");
        folder.Write("Google/Chrome/User Data/Default/Secure Preferences", "{\"extensions\":{\"settings\":{" + string.Join(",", entries) + "}}}");
        return Profile(folder, "Google/Chrome/User Data/Default");
    }

    private static string Entry(char letter, string rest) => $"\"{Id(letter)}\":{{\"location\":1,\"path\":\"{Id(letter)}\\\\1.0_0\",{rest}}}";

    private static string Manifest(string name, string rest = "") => $"\"manifest\":{{\"name\":\"{name}\",\"version\":\"1.0\",\"manifest_version\":3{rest}}}";

    [Fact]
    public void ChromiumExtensionsHaveTheirNameStateSourceAndAccess() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = Chromium(folder,
            Entry('a', "\"from_webstore\":true,\"first_install_time\":\"13350000000000000\",\"last_update_time\":\"13360000000000000\",\"withholding_permissions\":false,"
                + "\"active_permissions\":{\"api\":[\"cookies\",{\"usbDevices\":[" + "\"" + Marker + "\"" + "]}],\"explicit_host\":[\"<all_urls>\"],\"manifest_permissions\":[],\"scriptable_host\":[\"https://a.example/*\"]},"
                + Manifest("Reader", ",\"description\":\"Reads pages\",\"update_url\":\"" + Store + "\"")),
            Entry('b', "\"disable_reasons\":[1,8388608],\"withholding_permissions\":true,\"active_permissions\":{\"api\":[],\"explicit_host\":[\"*://*/*\"]},"
                + "\"runtime_granted_permissions\":{\"explicit_host\":[\"https://b.example/*\"]}," + Manifest("Limited")),
            Entry('c', "\"disable_reasons\":3,\"state\":0," + Manifest("Older", ",\"theme\":{},\"update_url\":\"" + EdgeStore + "\"")),
            $"\"{Id('d')}\":{{\"location\":7,\"path\":\"{Id('d')}\\\\1.0_0\",{Manifest("Policy", ",\"update_url\":\"" + Store + "\"")}}}",
            $"\"{Id('e')}\":{{\"location\":4,\"path\":\"C:\\\\Users\\\\someone\\\\my-extension\",\"active_permissions\":{{\"api\":[\"tabs\"]}}}}",
            $"\"{Id('f')}\":{{\"location\":5,\"path\":\"C:\\\\Program Files\\\\Browser\\\\resources\\\\pdf\",{Manifest("PDF Viewer", ",\"update_url\":\"" + Store + "\"")}}}",
            // A registry entry points to any file, so its update address proves nothing.
            $"\"{Id('g')}\":{{\"location\":3,\"path\":\"{Id('g')}\\\\1.0_0\",\"blacklist_state\":1,{Manifest("Sideloaded", ",\"update_url\":\"" + Store + "\"")}}}",
            // Notes about extensions that are gone, and an old kind of bookmark.
            $"\"{Id('h')}\":{{\"ack_external\":true}}", $"\"{Id('i')}\":{{\"location\":2,\"state\":2,\"path\":\"x\"}}", Entry('j', "\"creation_flags\":17," + Manifest("Bookmark")));

        BrowserExtensionsResult result = profile.LoadExtensions();

        Assert.Empty(result.Diagnostics);
        Assert.Equal(new[] {
            "Limited|Extension|Unknown|False|User,UnsupportedManifestVersion||https://b.example/*|True|",
            "Older|Theme|Store|False|User,MorePermissions||||https://microsoftedge.microsoft.com/addons/detail/" + Id('c'),
            "PDF Viewer|Extension|BuiltIn|True|||||",
            "Policy|Extension|Policy|True|||||https://chromewebstore.google.com/detail/" + Id('d'),
            "Reader|Extension|Store|True||cookies,usbDevices|<all_urls>,https://a.example/*|False|https://chromewebstore.google.com/detail/" + Id('a'),
            "Sideloaded|Extension|OtherProgram|False|Blocked||||",
            "|Unknown|Unpacked|True||tabs|||"
        }, result.Extensions.Select(extension => string.Join("|", extension.Name ?? "", extension.Kind, extension.Source, extension.IsEnabled, string.Join(",", extension.DisabledReasons),
            string.Join(",", extension.Permissions!), string.Join(",", extension.Sites!), extension.IsSiteAccessLimited, extension.StoreUrl)));

        BrowserExtensionInfo reader = result.Extensions[4], unpacked = result.Extensions[6];
        Assert.Equal((BrowserKind.Chrome, "Default", Id('a'), "Reads pages", "1.0", 3, true),
            (reader.Browser, reader.ProfileName, reader.Id, reader.Description, reader.Version, reader.ManifestVersion, reader.CanAccessAllSites));
        Assert.Equal(new DateTimeOffset(1601, 1, 1, 0, 0, 0, TimeSpan.Zero).AddSeconds(13350000000), reader.Installed);
        Assert.Equal(new DateTimeOffset(1601, 1, 1, 0, 0, 0, TimeSpan.Zero).AddSeconds(13360000000), reader.Updated);
        Assert.False(result.Extensions[0].CanAccessAllSites);
        Assert.Equal("C:\\Users\\someone\\my-extension", unpacked.UnpackedFolder);
    }

    [Fact]
    public void ANameComesFromTheExtensionsOwnTranslations() {
        using var folder = new TemporaryFolder();
        string version = "Google/Chrome/User Data/Default/Extensions/" + Id('a') + "/1.0_0/";
        folder.Write(version + "_locales/pt_BR/messages.json", "{\"other\":{\"message\":\"x\"}}");
        folder.Write(version + "_locales/pt/messages.json", "{\"appname\":{\"message\":\"Leitor $who$ $$1\",\"placeholders\":{\"WHO\":{\"content\":\"de teste\"}}}}");
        folder.Write(version + "_locales/en/messages.json", "\uFEFF{\"appName\":{\"message\":\"Reader\"},\"appDesc\":{\"message\":\"Reads\"}}");
        // Newer versions can leave the manifest out of the settings.
        folder.Write("Google/Chrome/User Data/Default/Extensions/" + Id('b') + "/1.0_0/manifest.json",
            "{\"name\":\"From disk\",\"version\":\"2.5\",\"manifest_version\":2,\"permissions\":[\"tabs\",\"http://*/*\"],\"content_scripts\":[{\"matches\":[\"https://c.example/*\"]}]}");
        BrowserProfile profile = Chromium(folder, Entry('a', Manifest("__MSG_appName__", ",\"description\":\"__MSG_appDesc__\",\"current_locale\":\"pt_BR\",\"default_locale\":\"en\"")),
            Entry('b', "\"from_webstore\":false"), Entry('c', Manifest("__MSG_missing__")));

        IReadOnlyList<BrowserExtensionInfo> extensions = profile.LoadExtensions().Extensions;

        Assert.Equal(new[] { "From disk", "Leitor de teste $1", null }, extensions.Select(extension => extension.Name));
        Assert.Equal("Reads", extensions[1].Description);
        Assert.Equal(("2.5", 2, "tabs", "https://c.example/*,http://*/*"),
            (extensions[0].Version, extensions[0].ManifestVersion, string.Join(",", extensions[0].Permissions!), string.Join(",", extensions[0].Sites!)));
    }

    [Theory]
    [InlineData("..\\\\..\\\\outside")]
    [InlineData("{id}\\\\..\\\\..\\\\..\\\\outside")]
    [InlineData("{id}/..")]
    [InlineData("{other}\\\\1.0_0")]
    [InlineData("{root}/outside")]
    public void AStoredPathNeverLeadsOutOfTheExtensionsOwnFolder(string path) {
        using var folder = new TemporaryFolder();
        string manifest = "{\"name\":\"" + Marker + "\",\"version\":\"1\"}";
        foreach (string place in new[] { "outside", "Google/Chrome/User Data/Default", "Google/Chrome/User Data/Default/Extensions", "Google/Chrome/User Data/Default/Extensions/" + Id('b') + "/1.0_0", "Google/Chrome/User Data/outside" })
            folder.Write(place + "/manifest.json", manifest);
        path = path.Replace("{id}", Id('a')).Replace("{other}", Id('b')).Replace("{root}", folder.Root.Replace("\\", "\\\\"));

        BrowserExtensionInfo extension = Assert.Single(Chromium(folder, $"\"{Id('a')}\":{{\"location\":1,\"path\":\"{path}\"}}").LoadExtensions().Extensions);

        Assert.Null(extension.Name);
        Assert.Null(extension.Permissions);
        Assert.Null(extension.CanAccessAllSites);
    }

#if NET
    [Fact]
    public void ALinkInTheExtensionsFolderIsNotFollowed() {
        using var folder = new TemporaryFolder();
        folder.Write("outside/manifest.json", "{\"name\":\"" + Marker + "\"}");
        string parent = Directory.CreateDirectory(folder.At("Google/Chrome/User Data/Default/Extensions/" + Id('a'))).FullName;
        try {
            Directory.CreateSymbolicLink(Path.Combine(parent, "1.0_0"), folder.At("outside"));
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            // Windows allows links only in developer mode or as an administrator. A junction needs neither.
            using var process = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{Path.Combine(parent, "1.0_0")}\" \"{folder.At("outside")}\"") { CreateNoWindow = true, RedirectStandardOutput = true })!;
            process.WaitForExit();
            Assert.Equal(0, process.ExitCode);
        }

        BrowserExtensionsResult result = Chromium(folder, Entry('a', "\"from_webstore\":true")).LoadExtensions();

        Assert.Null(Assert.Single(result.Extensions).Name);
        Assert.Contains("link to another place", Assert.Single(result.Diagnostics).Message);
        Directory.Delete(Path.Combine(parent, "1.0_0"));
    }
#endif

    [Fact]
    public void DamagedEntriesAreReportedAndTheRestIsKept() {
        using var folder = new TemporaryFolder();
        folder.Write("Google/Chrome/User Data/Default/Extensions/" + Id('d') + "/1.0_0/manifest.json", "{\"name\":" + Marker);
        // Too large for a manifest, which must not stop the others from being listed.
        folder.Write("Google/Chrome/User Data/Default/Extensions/" + Id('e') + "/1.0_0/manifest.json", "{\"name\":\"" + new string('x', 4 * 1024 * 1024) + "\"}");
        BrowserProfile profile = Chromium(folder, $"\"{Id('a')}\":\"{Marker}\"", $"\"{Marker}\":{{}}", $"\"{Id('b')}\":{{\"location\":1,\"path\":\"x\" {Marker}}}",
            Entry('c', Manifest("Kept")), Entry('d', "\"from_webstore\":true"), Entry('e', "\"from_webstore\":true"));

        BrowserExtensionsResult result = profile.LoadExtensions();

        Assert.Equal(new[] { "Kept", null, null }, result.Extensions.Select(extension => extension.Name));
        Assert.Equal(new[] { Id('a'), "extensions.settings", Id('d') }, result.Diagnostics.Select(diagnostic => diagnostic.Location));
        Assert.Contains("(2 times)", result.Diagnostics[0].Message);
        Assert.Contains("(2 times)", result.Diagnostics[2].Message);
        AssertNoMarker(result);

        // Without the file that lists them, the other one alone must not look like "no extensions".
        folder.Write("Google/Chrome/User Data/Default/Secure Preferences", "{\"a\":" + Marker);
        AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => profile.LoadExtensions()));
        folder.Write("Google/Chrome/User Data/Default/Preferences", "{\"homepage\":\"https://example.com/\"}");
        BrowserSettingsInfo settings = profile.LoadSettings();
        Assert.Equal("https://example.com/", Assert.Single(settings.HomePages!));
        Assert.Equal("Secure Preferences", Assert.Single(settings.Diagnostics).Location);

        folder.Write("firefox/prefs.js", "");
        folder.Write("firefox/extensions.json", "{\"addons\":[5,{\"id\":\"good@example.com\",\"type\":\"extension\",\"active\":true} " + Marker + "]}");
        BrowserExtensionsResult firefox = Profile(folder, "firefox").LoadExtensions();
        Assert.Equal("good@example.com", Assert.Single(firefox.Extensions).Id);
        Assert.Equal(2, firefox.Diagnostics.Count);
        folder.Write("firefox/extensions.json", Marker);
        AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => Profile(folder, "firefox").LoadExtensions()));
    }

    [Fact]
    public void FirefoxExtensionsHaveTheirNameStateSourceAndAccess() {
        using var folder = new TemporaryFolder();
        folder.Write("firefox/prefs.js", "");
        string Addon(string id, string place, string rest, string type = "extension") =>
            $"{{\"id\":\"{id}\",\"type\":\"{type}\",\"version\":\"2.1\",\"location\":\"{place}\",\"defaultLocale\":{{\"name\":\"{id.Split('@')[0]}\",\"description\":\"About\",\"creator\":\"{Marker}\"}},{rest}}}";
        folder.Write("firefox/extensions.json", "{\"schemaVersion\":37,\"addons\":[" + string.Join(",",
            Addon("a@example.com", "app-profile", "\"active\":true,\"visible\":true,\"manifestVersion\":3,\"installDate\":1760000000000,\"updateDate\":1770000000000,"
                + "\"userPermissions\":{\"permissions\":[\"tabs\"],\"origins\":[]},\"requestedPermissions\":{\"permissions\":[],\"origins\":[\"<all_urls>\"]},"
                + "\"installTelemetryInfo\":{\"source\":\"amo\",\"sourceURL\":\"" + Marker + "\"}"),
            Addon("b@example.com", "app-profile", "\"active\":false,\"userDisabled\":true,\"sourceURI\":\"file:///C:/Users/" + Marker + "/b.xpi\",\"installTelemetryInfo\":{\"source\":\"about:addons\"}"),
            Addon("c@example.com", "app-profile", "\"active\":false,\"appDisabled\":true,\"signedState\":-1,\"foreignInstall\":true"),
            Addon("d@example.com", "app-profile", "\"active\":false,\"appDisabled\":true,\"signedState\":2,\"blocklistState\":2,\"sourceURI\":\"https://addons.mozilla.org/firefox/downloads/d.xpi?" + Marker + "\""),
            Addon("e@example.com", "app-profile", "\"active\":true,\"installTelemetryInfo\":{\"source\":\"enterprise-policy\"}"),
            Addon("f@example.com", "app-builtin-addons", "\"active\":false,\"userDisabled\":true", "theme"),
            Addon("g@example.com", "app-global", "\"active\":true", "dictionary"),
            Addon("h@example.com", "app-global", "\"visible\":false")) + "]}");

        BrowserExtensionsResult result = Profile(folder, "firefox").LoadExtensions();

        Assert.Empty(result.Diagnostics);
        Assert.Equal(new[] {
            "a|Extension|Store|True||https://addons.mozilla.org/firefox/addon/a%40example.com/", "b|Extension|Unknown|False|User|", "c|Extension|OtherProgram|False|NotVerified|",
            "d|Extension|Store|False|Blocked|https://addons.mozilla.org/firefox/addon/d%40example.com/", "e|Extension|Policy|True||", "f|Theme|BuiltIn|False|User|", "g|Dictionary|OtherProgram|True||"
        }, result.Extensions.Select(extension => string.Join("|", extension.Name, extension.Kind, extension.Source, extension.IsEnabled, string.Join(",", extension.DisabledReasons), extension.StoreUrl)));
        BrowserExtensionInfo first = result.Extensions[0];
        Assert.Equal(("tabs", true, null, 3, "2.1", "About"), (string.Join(",", first.Permissions!), first.CanAccessAllSites, first.IsSiteAccessLimited, first.ManifestVersion, first.Version, first.Description));
        Assert.Equal((1760000000L, 1770000000L), (first.Installed!.Value.ToUnixTimeSeconds(), first.Updated!.Value.ToUnixTimeSeconds()));
        Assert.Null(result.Extensions[1].Permissions);
        AssertNoMarker(result);
    }

    [Fact]
    public void ChromiumSettingsPreferTheAccountsAndTheProtectedValue() {
        using var folder = new TemporaryFolder();
        const string data = "Google/Chrome/User Data";
        folder.Write(data + "/Local State", "{\"intl\":{\"app_locale\":\"pl\"},\"os_crypt\":" + Unread + "}");
        folder.Write(data + "/Default/Preferences", "{\"homepage\":\"https://old.example/\",\"homepage_is_newtabpage\":false,\"session\":{\"restore_on_startup\":5,\"startup_urls\":[\"https://user:pass@a.example/x?token=1#y\"]},"
            + "\"account_values\":{\"session\":{\"restore_on_startup\":4}},\"download\":{\"default_directory\":\"D:\\\\Files\",\"prompt_for_download\":true},\"intl\":{\"selected_languages\":\"pl,en-US\"},"
            + "\"credentials_enable_service\":false,\"autofill\":{\"profile_enabled\":true},\"sync\":{\"has_setup_completed\":true},\"safebrowsing\":{\"enabled\":true}}");
        folder.Write(data + "/Default/Secure Preferences", "{\"homepage\":\"https://home.example/?key=1\",\"default_search_provider_data\":{\"template_url_data\":{\"short_name\":\"Example Search\"}}}");
        BrowserProfile profile = Profile(folder, data);

        BrowserSettingsInfo settings = profile.LoadSettings(new BrowserSettingsLoadOptions { RemoveQueryStrings = true });

        Assert.Empty(settings.Diagnostics);
        Assert.Equal((BrowserKind.Chrome, "https://home.example/", false, BrowserStartup.Pages, "https://a.example/x", "Example Search", "D:\\Files"),
            (settings.Browser, Assert.Single(settings.HomePages!), settings.IsHomePageNewTab, settings.Startup, Assert.Single(settings.StartupPages!), settings.SearchEngine, settings.DownloadFolder));
        Assert.Equal((true, "pl", "pl,en-US", false, true, true, true),
            (settings.AsksWhereToSave, settings.DisplayLanguage, string.Join(",", settings.PageLanguages!), settings.SavesPasswords, settings.SavesFormData, settings.IsSyncOn, settings.IsSafeBrowsingOn));
        Assert.Equal("https://a.example/x?token=1#y", Assert.Single(profile.LoadSettings().StartupPages!));
        Assert.Equal("https://home.example/?key=1", Assert.Single(profile.LoadSettings().HomePages!));
        // The caller named only the profile's folder, and the file with the language is outside it.
        Assert.Null(Profile(folder, data + "/Default").LoadSettings().DisplayLanguage);
    }

    /// <summary>A password in an address is a password, so it is never returned, with or without the query string.</summary>
    [Theory]
    [InlineData("https://u:secret@host.example/a?q=1#f", "https://host.example/a", "?q=1#f")]
    [InlineData("//u:secret@host.example/a?q=1", "//host.example/a", "?q=1")]
    [InlineData("u:secret@host.example/a", "host.example/a")]
    [InlineData("HTTPS://u:secret@host.example/", "HTTPS://host.example/")]
    [InlineData("https:\\\\u:secret@host.example\\a", "https:\\\\host.example\\a")]
    [InlineData("\\\\u:secret@host.example/", "\\\\host.example/")]
    [InlineData("https:/u:secret@host.example/", "https:/host.example/")]
    [InlineData("https:u:secret@host.example/", "host.example/")]
    [InlineData("  \t https://u:secret@host.example/", "https://host.example/")]
    [InlineData("https:// u:secret@host.example/", "https:// host.example/")]
    [InlineData("ht\ttps://u:sec\u200bret@host.example/", "ht tps://host.example/")]
    [InlineData("https://u@x:secret@secret@host.example/", "https://host.example/")]
    [InlineData("https://u%40x:secret%2Fsecret@host.example/", "https://host.example/")]
    [InlineData("https://u:secret%40host.example/", "https://host.example/")]
    [InlineData("https://u:secret/secret@host.example/", "https://host.example/")]
    [InlineData("https://u:secret#secret?secret@host.example/a?q=1", "https://host.example/a", "?q=1")]
    [InlineData("https://u:secret", "https://u")]
    [InlineData("view-source:https://u:secret@host.example/a?q=1", "view-source:https://host.example/a", "?q=1")]
    [InlineData("view-source:view-source:http://u:secret@host.example/", "view-source:view-source:http://host.example/")]
    [InlineData("https%3A%2F%2Fu%3Asecret%40host.example%2F", "host.example%2F")]
    [InlineData("about:reader?url=https%3A%2F%2Fu%3Asecret%40host.example%2Fa", "about:reader", "?url=https%3A%2F%2Fhost.example%2Fa")]
    [InlineData("https://a.example/?next=http://u:secret@host.example/&x=%252F%252Fa", "https://a.example/", "?next=http://host.example/&x=%252F%252Fa")]
    [InlineData("https://a.example/?next=https%253A%252F%252Fu%253Asecret%2540host.example", "https://a.example/", "?next=https%253A%252F%252Fhost.example")]
    // Nothing to remove here.
    [InlineData("https://host.example:8443/@name/a:b@c?mail=a@b.example", "https://host.example:8443/@name/a:b@c", "?mail=a@b.example")]
    [InlineData("http://[::1]:80/@a", "http://[::1]:80/@a")]
    [InlineData("file:///C:/me@home/start.html", "file:///C:/me@home/start.html")]
    [InlineData("about:blank", "about:blank")]
    [InlineData("x://u:secret@host.example/", "x://host.example/")]
    [InlineData("https://", "https://")]
    [InlineData("//", "//")]
    public void APasswordInAnAddressIsNeverReturned(string stored, string expected, string query = "") {
        using var folder = new TemporaryFolder();
        string text = stored.Replace("\\", "\\\\").Replace("\t", "\\t");
        folder.Write("chromium/Preferences", "{\"homepage\":\"" + text + "\",\"session\":{\"startup_urls\":[\"" + text + "\"]}}");
        folder.Write("firefox/prefs.js", "user_pref(\"browser.startup.homepage\", \"" + text.Replace("\\t", "\\x09") + "\");");

        foreach (BrowserProfile profile in new[] { Profile(folder, "chromium"), Profile(folder, "firefox") }) {
            BrowserSettingsInfo full = profile.LoadSettings(), shortened = profile.LoadSettings(new BrowserSettingsLoadOptions { RemoveQueryStrings = true });
            Assert.Equal(expected + query, Assert.Single(full.HomePages!));
            Assert.Equal(expected, Assert.Single(shortened.HomePages!));
            Assert.Equal(full.StartupPages ?? full.HomePages, full.HomePages);
            Assert.Equal(shortened.StartupPages ?? shortened.HomePages, shortened.HomePages);
        }
    }

    [Fact]
    public void AVeryLongAddressIsCleanedQuickly() {
        string address = "https://a.example/" + string.Concat(Enumerable.Repeat("x://a:b/", 250_000));
        var time = System.Diagnostics.Stopwatch.StartNew();
        Assert.DoesNotContain("a:b", AddressCredentials.Remove(address));
        Assert.True(time.Elapsed < TimeSpan.FromSeconds(20), time.Elapsed.ToString());
    }

    [Fact]
    public void DamageNeverLooksLikeAnExtensionOrSettingThatIsNotThere() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = Chromium(folder);
        const string secure = "Google/Chrome/User Data/Default/Secure Preferences";
        foreach (string content in new[] { "{\"extensions\":{" + Marker + "}}", "{\"extensions\":5}", "{\"extensions\":{\"settings\":[]}}" }) {
            folder.Write(secure, content);
            AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => profile.LoadExtensions()));
        }
        // The other file is still used.
        folder.Write("Google/Chrome/User Data/Default/Preferences", "{\"extensions\":{\"settings\":{" + Entry('a', Manifest("Kept")) + "}},\"session\":{" + Marker + "},\"download\":{\"prompt_for_download\":1.0}}");
        folder.Write(secure, "{\"extensions\":{" + Marker + "}}");
        BrowserExtensionsResult kept = profile.LoadExtensions();
        Assert.Equal("Kept", Assert.Single(kept.Extensions).Name);
        Assert.Equal("extensions", Assert.Single(kept.Diagnostics).Location);
        Assert.Equal(new[] { "session", "download.prompt_for_download" }, profile.LoadSettings().Diagnostics.Select(diagnostic => diagnostic.Location));

        folder.Write("Google/Chrome/User Data/Default/Preferences", "{\"session\":{\"restore_on_startup\":1.9}}");
        BrowserSettingsInfo fraction = profile.LoadSettings();
        Assert.Null(fraction.Startup);
        Assert.Equal("session.restore_on_startup", Assert.Single(fraction.Diagnostics).Location);

        foreach (string entry in new[] { "\"location\":\"" + Marker + "\",\"path\":\"x\"", "\"location\":1.5,\"path\":\"x\"", "\"location\":1,\"path\":5", "\"location\":1", "\"path\":\"x\"" }) {
            BrowserExtensionsResult result = Chromium(folder, "\"" + Id('a') + "\":{" + entry + "}", "\"" + Id('b') + "\":{\"location\":5}").LoadExtensions();
            Assert.Empty(result.Extensions);
            Assert.Equal(Id('a'), Assert.Single(result.Diagnostics).Location);
            AssertNoMarker(result);
        }
        // Whether these are on isn't clear, and the result says so.
        foreach (string state in new[] { "\"disable_reasons\":\"x\"", "\"disable_reasons\":[\"x\"]", "\"state\":\"x\"", "\"blacklist_state\":\"x\"" })
            Assert.Contains("may be turned off", Assert.Single(Chromium(folder, Entry('a', state + "," + Manifest("One"))).LoadExtensions().Diagnostics).Message);
    }

    [Theory]
    // The user's choice can be wider than what the extension asked for, and only what is in both counts.
    [InlineData("\"https://maps.example.com/*\"", "\"https://*.example.com/*\"", "https://maps.example.com/*", false)]
    [InlineData("\"*://maps.example.com/*\"", "\"https://*.example.com/*\"", "https://maps.example.com/*", false)]
    [InlineData("\"https://*.maps.example.com/*\",\"http://*.example.com/*\"", "\"*://*.example.com/*\"", "https://*.maps.example.com/*,http://*.example.com/*", false)]
    [InlineData("\"<all_urls>\"", "\"https://b.example/*\",\"file:///*\"", "https://b.example/*,file:///*", false)]
    [InlineData("\"https://example.com/*\"", "\"<all_urls>\"", "https://example.com/*", false)]
    [InlineData("\"<all_urls>\"", "\"<all_urls>\"", "<all_urls>", true)]
    [InlineData("\"https://a.example/*\"", "\"https://ba.example/*\",\"https://*.a.example.org/*\",\"http://a.example/*\",\"https://a.example:8080/*\"", "https://a.example:8080/*", false)]
    [InlineData("\"https://a.example/x*\"", "\"https://a.example/*\"", "https://a.example/x*", false)]
    [InlineData("\"https://a.example/*\"", "", "", false)]
    // These aren't clear.
    [InlineData("\"https://a.example/x*\"", "\"https://a.example/*y\"", "", null)]
    [InlineData("\"https://a.example/*\"", "\"odd\"", "", null)]
    [InlineData("\"https://a.example/*\"", "5", "", null)]
    public void ALimitedExtensionHasOnlyTheSitesThatWereAskedForAndAllowed(string asked, string granted, string expected, bool? everySite) {
        using var folder = new TemporaryFolder();
        foreach (string kind in new[] { "explicit_host", "scriptable_host" }) {
            BrowserExtensionsResult result = Chromium(folder, Entry('a', "\"withholding_permissions\":true,\"active_permissions\":{\"" + kind + "\":[" + asked + "]},\"runtime_granted_permissions\":{\"" + kind + "\":[" + granted + "]}")).LoadExtensions();

            BrowserExtensionInfo extension = Assert.Single(result.Extensions);
            Assert.Equal(expected, string.Join(",", extension.Sites!));
            Assert.Equal(everySite, extension.CanAccessAllSites);
            Assert.Equal(everySite == null ? 1 : 0, result.Diagnostics.Count);
        }
    }

    [Fact]
    public void AccessThatIsNotFullyKnownIsNeverUnderstated() {
        using var folder = new TemporaryFolder();
        string many = string.Join(",", Enumerable.Range(0, 3000).Select(number => "\"https://s" + number + ".example/*\""));
        BrowserExtensionInfo One(string rest, int diagnostics) {
            BrowserExtensionsResult result = Chromium(folder, Entry('a', rest)).LoadExtensions();
            Assert.Equal(diagnostics, result.Diagnostics.Count);
            return Assert.Single(result.Extensions);
        }

        BrowserExtensionInfo complete = One("\"active_permissions\":{\"explicit_host\":[" + many + "],\"scriptable_host\":[\"<all_urls>\"]}", 0);
        Assert.True(complete.CanAccessAllSites);
        Assert.Equal(3001, complete.Sites!.Count);
        Assert.False(One("\"active_permissions\":{\"explicit_host\":[" + many + "]}", 0).CanAccessAllSites);
        Assert.Null(One("\"active_permissions\":{\"scriptable_host\":[\"https://*/*.pdf\"]}", 0).CanAccessAllSites);
        foreach (string damaged in new[] { "\"active_permissions\":{\"explicit_host\":[5]}", "\"active_permissions\":{\"explicit_host\":\"x\"}", "\"active_permissions\":7", "\"withholding_permissions\":7,\"active_permissions\":{\"explicit_host\":[\"https://a.example/*\"]}",
            "\"withholding_permissions\":true,\"active_permissions\":{},\"runtime_granted_permissions\":7", Manifest("One", ",\"content_scripts\":[5]"), Manifest("One", ",\"host_permissions\":7") })
            Assert.Null(One(damaged, 1).CanAccessAllSites);

        folder.Write("firefox/prefs.js", "");
        folder.Write("firefox/extensions.json", "{\"addons\":[{\"id\":\"a@example.com\",\"type\":\"extension\",\"userPermissions\":{\"origins\":[" + many + "]},\"requestedPermissions\":{\"origins\":[\"<all_urls>\"]}},"
            + "{\"id\":\"b@example.com\",\"type\":\"extension\",\"active\":\"x\",\"userPermissions\":{\"origins\":[]},\"requestedPermissions\":{\"origins\":\"x\"}}]}");
        BrowserExtensionsResult firefox = Profile(folder, "firefox").LoadExtensions();
        Assert.Equal(new bool?[] { true, null }, firefox.Extensions.Select(extension => extension.CanAccessAllSites));
        Assert.Equal(2, firefox.Diagnostics.Count);
    }

    [Fact]
    public void SettingsThatAreNotStoredOrDamagedAreNull() {
        using var folder = new TemporaryFolder();
        folder.Write("chromium/Preferences", "{}");
        BrowserSettingsInfo empty = Profile(folder, "chromium").LoadSettings();
        Assert.Empty(empty.Diagnostics);
        Assert.All(Settings(empty), value => Assert.Null(value));

        folder.Write("chromium/Preferences", "{\"homepage\":[\"" + Marker + "\"],\"session\":{\"restore_on_startup\":99},\"sync\":{\"has_setup_completed\":false},\"download\":" + Marker + ",\"credentials_enable_service\":\"" + Marker + "\"}");
        BrowserSettingsInfo damaged = Profile(folder, "chromium").LoadSettings();
        Assert.All(Settings(damaged), value => Assert.Null(value));
        Assert.Equal(new[] { "homepage", "session.restore_on_startup", "download", "credentials_enable_service" }, damaged.Diagnostics.Select(diagnostic => diagnostic.Location));
        AssertNoMarker(damaged);

        folder.Write("Microsoft/Edge/User Data/Default/Preferences", "{\"safebrowsing\":{\"enabled\":true}}");
        Assert.Null(Profile(folder, "Microsoft/Edge/User Data/Default").LoadSettings().IsSafeBrowsingOn);

        folder.Write("firefox/prefs.js", "// Mozilla User Preferences\n");
        BrowserSettingsInfo firefox = Profile(folder, "firefox").LoadSettings();
        Assert.False(firefox.IsSyncOn);
        Assert.All(Settings(firefox).Where(value => value is not bool), value => Assert.Null(value));

        static IEnumerable<object?> Settings(BrowserSettingsInfo settings) => typeof(BrowserSettingsInfo).GetProperties()
            .Where(property => property.Name is not (nameof(BrowserSettingsInfo.Browser) or nameof(BrowserSettingsInfo.ProfileName) or nameof(BrowserSettingsInfo.Diagnostics)))
            .Select(property => property.GetValue(settings));
    }

    [Fact]
    public void FirefoxSettingsComeFromTheirOwnLines() {
        using var folder = new TemporaryFolder();
        folder.Write("firefox/prefs.js", "/* user_pref(\"browser.startup.page\", 0); */\r\n# user_pref(\"browser.startup.page\", 0);\r\n"
            + "user_pref(\"other.text\", \"user_pref(\\\"browser.startup.page\\\", 0);\");\r\n"
            + "user_pref(\"browser.startup.homepage\", \"https://a.example/?t=1|https://b.example/\\u017c|user:pass@c.example/x?t=1\");\r\nuser_pref(\"browser.startup.page\", 1);\r\nuser_pref(\"browser.startup.page\", 3);\r\n"
            + "user_pref(\"browser.download.folderList\", 2);\r\nuser_pref(\"browser.download.dir\", \"D:\\\\Files\");\r\nuser_pref(\"browser.download.useDownloadDir\", false);\r\n"
            + "user_pref(\"intl.locale.requested\", \"pl,en-US\");\r\nuser_pref(\"intl.accept_languages\", \"pl, en\");\r\nuser_pref(\"signon.rememberSignons\", false);\r\n"
            + "user_pref(broken " + Marker + ");\r\nuser_pref(\"browser.formfill.enable\", true);\r\nuser_pref(\"browser.safebrowsing.malware.enabled\", false);\r\nuser_pref(\"services.sync.username\", \"" + Marker + "@example.com\");\r\n");
        folder.Write("firefox/search.json.mozlz4", MozillaLz4.Encode(Encoding.UTF8.GetBytes("{\"metaData\":{\"defaultEngineId\":\"two\",\"appDefaultEngineId\":\"one\",\"hash\":" + Unread + "},"
            + "\"engines\":[{\"id\":\"one\",\"_name\":\"First\"},{\"id\":\"two\",\"_name\":\"Second\",\"_urls\":" + Unread + "}]}"), default));

        BrowserSettingsInfo settings = Profile(folder, "firefox").LoadSettings(new BrowserSettingsLoadOptions { RemoveQueryStrings = true });

        Assert.Equal(("https://a.example/|https://b.example/\u017c|c.example/x", BrowserStartup.LastSession, "D:\\Files", true, "pl", "pl,en"),
            (string.Join("|", settings.HomePages!), settings.Startup, settings.DownloadFolder, settings.AsksWhereToSave, settings.DisplayLanguage, string.Join(",", settings.PageLanguages!)));
        Assert.Equal((false, true, false, true, "Second"), (settings.SavesPasswords, settings.SavesFormData, settings.IsSafeBrowsingOn, settings.IsSyncOn, settings.SearchEngine));
        Assert.Equal("prefs.js", Assert.Single(settings.Diagnostics).Location);
        AssertNoMarker(settings);

        // A folder that was chosen once stays in the file after the system's own is used again.
        folder.Write("firefox/prefs.js", "user_pref(\"browser.download.folderList\", 1);user_pref(\"browser.download.dir\", \"D:\\\\Files\");");
        Assert.Null(Profile(folder, "firefox").LoadSettings().DownloadFolder);
    }

    /// <summary>Everything in the files that this library doesn't document as read is a marker, and no output may have one.</summary>
    [Fact]
    public void NothingElseInAProfileReachesAnyOutput() {
        using var folder = new TemporaryFolder();
        const string data = "Google/Chrome/User Data", profile = data + "/Default";
        folder.Write(data + "/Local State", "{\"os_crypt\":{\"encrypted_key\":" + Unread + "},\"intl\":{\"app_locale\":\"en-US\",\"other\":" + Unread + "},\"profile\":{\"info_cache\":{\"Default\":{\"name\":\"Home\","
            + "\"user_name\":\"" + Marker + "@example.com\",\"gaia_name\":\"" + Marker + "\",\"gaia_id\":\"" + Marker + "\"}}}}");
        folder.Write(profile + "/Preferences", "{\"account_info\":" + Unread + ",\"google\":{\"services\":{\"account_id\":\"" + Marker + "\",\"last_username\":\"" + Marker + "\"}},"
            + "\"homepage\":\"https://user:" + Marker + "@home.example/?" + Marker + "#" + Marker + "\",\"session\":{\"restore_on_startup\":4,\"startup_urls\":[\"https://a.example/?" + Marker + "\"],\"" + Marker + "\":1},"
            + "\"sync\":{\"has_setup_completed\":true,\"transport_data_per_account\":{\"" + Marker + "\":" + Unread + "},\"encryption_bootstrap_token_per_account\":" + Unread + "},"
            + "\"profile\":{\"name\":\"" + Marker + "\",\"content_settings\":" + Unread + "},\"autofill\":{\"profile_enabled\":true,\"other\":" + Unread + "},\"download\":{\"prompt_for_download\":" + Unread + "},"
            + "\"account_values\":{\"" + Marker + "\":" + Unread + "},\"" + Marker + "\":" + Unread + "}");
        folder.Write(profile + "/Secure Preferences", "{\"protection\":{\"macs\":" + Unread + ",\"super_mac\":\"" + Marker + "\"},\"default_search_provider_data\":{\"template_url_data\":{\"short_name\":\"Search\",\"url\":\"https://" + Marker + "/\"}},"
            + "\"extensions\":{\"install_signature\":" + Unread + ",\"settings\":{" + Entry('a', "\"active_permissions\":{\"api\":[{\"fileSystem\":[\"" + Marker + "\"]}],\"" + Marker + "\":1},\"install_parameter\":\"" + Marker + "\","
            + "\"preferences\":" + Unread + ",\"granted_permissions\":" + Unread + "," + Manifest("Reader", ",\"key\":\"" + Marker + "\",\"oauth2\":" + Unread + ",\"update_url\":\"https://" + Marker + "/\"")) + ","
            + $"\"{Id('b')}\":\"{Marker}\",\"{Marker}\":{{\"{Marker}\":1}}" + "}}}");
        // Opening one of these fails, because the test holds them.
        string[] closed = { "Cookies", "Network/Cookies", "Login Data", "Web Data", "History", "Bookmarks", "Sessions/Session_1", "Sync Data/LevelDB/CURRENT", "Local Extension Settings/" + Id('a') + "/CURRENT",
            "Sync Extension Settings/" + Id('a') + "/CURRENT", "IndexedDB/chrome-extension_" + Id('a') + "_0.indexeddb.leveldb/CURRENT", "Extension State/CURRENT", "Extension Rules/CURRENT", "Local Storage/leveldb/CURRENT" };
        string[] closedInFirefox = { "cookies.sqlite", "logins.json", "key4.db", "formhistory.sqlite", "sessionstore.jsonlz4", "signedInUser.json", "storage-sync-v2.sqlite", "extension-preferences.json",
            "browser-extension-data/a@example.com/storage.js", "storage/default/moz-extension+++x/idb/1.sqlite", "extension-settings.json" };
        folder.Write("firefox/prefs.js", "user_pref(\"services.sync.username\", \"" + Marker + "@example.com\");\nuser_pref(\"identity.fxaccounts.account.device.name\", \"" + Marker + "\");\nuser_pref(\"" + Marker + "\", \"" + Marker + "\");\n"
            + "user_pref(\"browser.startup.page\", \"" + Marker + "\");\nuser_pref(\"browser.startup.homepage\", \"https://home.example/?" + Marker + "\");\nuser_pref(\"browser.download.dir\", \"C:\\\\" + Marker + "\");\n" + Marker + ";\n");
        folder.Write("firefox/extensions.json", "{\"addons\":[{\"id\":\"a@example.com\",\"syncGUID\":\"" + Marker + "\",\"path\":\"C:\\\\Users\\\\" + Marker + "\",\"rootURI\":\"" + Marker + "\",\"sourceURI\":\"https://addons.mozilla.org/" + Marker + "\",\"active\":true,"
            + "\"startupData\":" + Unread + ",\"location\":\"" + Marker + "\",\"type\":\"" + Marker + "\",\"userPermissions\":{\"permissions\":[\"tabs\"],\"" + Marker + "\":1}},{\"id\":5,\"name\":\"" + Marker + "\"}]}");
        folder.Write("firefox/search.json.mozlz4", MozillaLz4.Encode(Encoding.UTF8.GetBytes("{\"metaData\":{\"defaultEngineId\":\"" + Marker + "\",\"region\":\"" + Marker + "\"},\"engines\":[{\"id\":\"x\",\"_name\":\"" + Marker + "\"}]}"), default));

        var held = new List<FileStream>();
        try {
            foreach (string path in closed.Select(name => profile + "/" + name).Concat(closedInFirefox.Select(name => "firefox/" + name)))
                held.Add(new FileStream(folder.Write(path, Marker), FileMode.Open, FileAccess.ReadWrite, FileShare.None));
            string[] before = Files(folder.Root);
            var options = new BrowserSettingsLoadOptions { RemoveQueryStrings = true };
            foreach (BrowserProfile found in new[] { Profile(folder, data), Profile(folder, "firefox") }) {
                BrowserSettingsInfo settings = found.LoadSettings(options);
                BrowserExtensionsResult extensions = found.LoadExtensions();
                Assert.True(settings.IsSyncOn);
                Assert.NotEmpty(settings.Diagnostics);
                Assert.Single(extensions.Extensions);
                Assert.NotEmpty(extensions.Diagnostics);
                AssertNoMarker(settings);
                AssertNoMarker(extensions);
                AssertNoMarker(found);
            }
            // Nothing was written, not even a time.
            Assert.Equal(before, Files(folder.Root));
        } finally {
            foreach (FileStream stream in held) stream.Dispose();
        }

        // Damage in a place that isn't read makes the file unreadable as a whole, and the errors don't quote it either.
        foreach (string damaged in new[] { "{\"" + Marker + "\\q" + Marker + "\":1}", "{\"a\":\"" + Marker, Marker }) {
            folder.Write(profile + "/Preferences", damaged);
            folder.Write(profile + "/Secure Preferences", damaged);
            folder.Write("firefox/extensions.json", damaged);
            AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => Profile(folder, profile).LoadSettings()));
            AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => Profile(folder, profile).LoadExtensions()));
            AssertNoMarker(Assert.Throws<OfficeInvalidFileException>(() => Profile(folder, "firefox").LoadExtensions()));
        }

        static string[] Files(string root) => Directory.GetFiles(root, "*", SearchOption.AllDirectories).OrderBy(path => path, StringComparer.Ordinal)
            .Select(path => path + "|" + new FileInfo(path).Length + "|" + File.GetLastWriteTimeUtc(path).Ticks).ToArray();
    }

    [Fact]
    public void WhatAProfileDoesNotHaveIsSaidInsteadOfReturnedAsEmpty() {
        using var folder = new TemporaryFolder();
        folder.Write("Safari/Bookmarks.plist", "");
        BrowserProfile safari = Profile(folder, "Safari");
        Assert.Contains("can't be listed", Assert.Throws<NotSupportedException>(() => safari.LoadExtensions()).Message);
        Assert.Throws<NotSupportedException>(() => safari.LoadSettings());

        folder.Write("chromium/Bookmarks", "{}");
        folder.Write("firefox/places.sqlite", "");
        foreach (BrowserProfile profile in new[] { Profile(folder, "chromium"), Profile(folder, "firefox") }) {
            Assert.Throws<FileNotFoundException>(() => profile.LoadExtensions());
            Assert.Throws<FileNotFoundException>(() => profile.LoadSettings());
        }

        BrowserProfile large = Chromium(folder, Entry('a', Manifest("One")), Entry('b', Manifest("Two")));
        Assert.Equal(nameof(BrowserExtensionsLoadOptions.MaxExtensions), Assert.Throws<OfficeLimitExceededException>(() => large.LoadExtensions(new BrowserExtensionsLoadOptions { MaxExtensions = 1 })).LimitName);
        Assert.Equal(nameof(BrowserExtensionsLoadOptions.MaxInputBytes), Assert.Throws<OfficeLimitExceededException>(() => large.LoadExtensions(new BrowserExtensionsLoadOptions { MaxInputBytes = 10 })).LimitName);
        Assert.Equal(nameof(BrowserSettingsLoadOptions.MaxInputBytes), Assert.Throws<OfficeLimitExceededException>(() => large.LoadSettings(new BrowserSettingsLoadOptions { MaxInputBytes = 10 })).LimitName);
    }

    [Fact]
    public void NamesHaveNoCharactersThatHideOrReorderText() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = Chromium(folder, Entry('a', Manifest("\\u202eevil\\u202c\\u200b\\r\\nname \\ud83d\\ude00", ",\"description\":\"" + new string('x', 5000) + "\"")));

        BrowserExtensionInfo extension = Assert.Single(profile.LoadExtensions().Extensions);

        Assert.Equal("evil  name \U0001F600", extension.Name);
        Assert.Equal(1001, extension.Description!.Length);
    }

    private static void AssertNoMarker(object output) => Assert.DoesNotContain(Marker, Describe(output, 0), StringComparison.OrdinalIgnoreCase);

    /// <summary>Every public and private property of the output, whatever is added to it later, and all of an exception.</summary>
    private static string Describe(object? value, int depth) {
        if (value is null || depth > 6) return string.Empty;
        if (value is string or IFormattable or bool) return Convert.ToString(value, CultureInfo.InvariantCulture) + "\n";
        var text = new StringBuilder(value.ToString()).Append('\n');
        if (value is IEnumerable items) {
            foreach (object? item in items) text.Append(Describe(item, depth + 1));
            return text.ToString();
        }
        if (value is Exception exception && exception.InnerException != null) text.Append(Describe(exception.InnerException, depth + 1));
        if (value.GetType().Namespace?.StartsWith("OfficeIMO", StringComparison.Ordinal) != true) return text.ToString();
        foreach (PropertyInfo property in value.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Where(property => property.GetIndexParameters().Length == 0 && property.Name != nameof(Exception.TargetSite)))
            text.Append(property.Name).Append('=').Append(Describe(property.GetValue(value), depth + 1));
        return text.ToString();
    }
}
