using OfficeIMO.Json;

namespace OfficeIMO.BrowserData.Tests;

public sealed class BrowserProfileTests {
    [Fact]
    public void AnOversizedFileIsNotReadToItsEndForAPlan() {
        using var folder = new TemporaryFolder();
        string path = folder.At("Bookmarks");
        using (FileStream file = File.Create(path)) file.SetLength(new BrowserBookmarksLoadOptions().MaxInputBytes + 1);
        Assert.EndsWith("|too large", ProfileState.Describe(new[] { new ProfileFile(path, isReadable: true) }, default));
    }

    private static readonly string Chrome = File.ReadAllText(BrowserTestFiles.Fixture("chrome-159.json"));

    private static string DataFolder(TemporaryFolder folder, string name = "Google/Chrome/User Data") {
        // The values that must not be read aren't JSON, so any reader that looks at them fails.
        folder.Write(name + "/Local State", "{\"os_crypt\":{\"encrypted_key\":[secret-key]},\"profile\":{\"info_cache\":{"
            + "\"Default\":{\"name\":\"Home\",\"user_name\":[someone@example.com]},\"Profile 1\":{\"name\":\"someone@example.com\"},\"..\":{\"name\":\"Up\"},\"Gone\":{\"name\":\"Gone\"}},"
            + "\"last_used\":\"Profile 1\"}}");
        folder.Write(name + "/Last Version", "159.0.1.2");
        folder.Write(name + "/Default/Bookmarks", Chrome);
        folder.Write(name + "/Profile 1/Preferences", "{}");
        folder.Write(name + "/System Profile/Preferences", "{}");
        folder.Write(name + "/Crashpad/metadata", "");
        return folder.At(name);
    }

    [Theory]
    [InlineData(BrowserKind.Chrome, "AppData/Local/Google/Chrome/User Data", "Library/Application Support/Google/Chrome", ".config/google-chrome")]
    [InlineData(BrowserKind.Edge, "AppData/Local/Microsoft/Edge/User Data", "Library/Application Support/Microsoft Edge", ".config/microsoft-edge")]
    [InlineData(BrowserKind.Firefox, "AppData/Roaming/Mozilla/Firefox", "Library/Application Support/Firefox", ".mozilla/firefox")]
    [InlineData(BrowserKind.Safari, null, "Library/Safari", null)]
    [InlineData(BrowserKind.Opera, "AppData/Roaming/Opera Software/Opera Stable", "Library/Application Support/com.operasoftware.Opera", ".config/opera")]
    [InlineData(BrowserKind.Vivaldi, "AppData/Local/Vivaldi/User Data", "Library/Application Support/Vivaldi", ".config/vivaldi")]
    public void DefaultFoldersAreTheDocumentedOnes(BrowserKind browser, string? windows, string mac, string? linux) {
        string? expected = OperatingSystemIsWindows ? windows : System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(System.Runtime.InteropServices.OSPlatform.OSX) ? mac : linux;
        string? actual = BrowserProfile.GetDefaultFolder(browser)?.Replace('\\', '/');
        if (expected == null) Assert.Null(actual);
        else Assert.EndsWith("/" + expected, actual);
    }

    [Fact]
    public void ChromiumProfilesAreListedWithoutTheirAccounts() {
        using var folder = new TemporaryFolder();
        string data = DataFolder(folder);

        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(data);

        Assert.Equal(new[] { ("Home", "Default", false), ("Profile 1", "Profile 1", true) }, profiles.Select(profile => (profile.Name, Path.GetFileName(profile.Path), profile.IsDefault)));
        Assert.All(profiles, profile => Assert.Equal((BrowserKind.Chrome, "159.0.1.2"), (profile.Browser, profile.BrowserVersion)));
        Assert.Equal("Home", Assert.Single(BrowserProfile.Find(folder.At("Google/Chrome/User Data/Default"))).Name);
        Assert.Equal(4, profiles[0].LoadBookmarks().GetBookmarks().Count);
        Assert.Null(profiles[0].LoadBookmarks().FilePath);
        Assert.Throws<FileNotFoundException>(() => profiles[1].LoadBookmarks());
        Assert.Empty(BrowserProfile.Find(folder.Root));
        Assert.Throws<DirectoryNotFoundException>(() => BrowserProfile.Find(folder.At("missing")));
    }

    [Theory]
    [InlineData("Roaming/Opera Software/Opera Stable", BrowserKind.Opera)]
    [InlineData("Application Support/com.operasoftware.Opera", BrowserKind.Opera)]
    [InlineData(".config/opera", BrowserKind.Opera)]
    [InlineData("Local/Vivaldi/User Data", BrowserKind.Vivaldi)]
    [InlineData(".config/vivaldi", BrowserKind.Vivaldi)]
    [InlineData("Roaming/Opera Software/Opera GX Stable", BrowserKind.Chromium)]
    [InlineData("Copied/operations", BrowserKind.Chromium)]
    public void OperaAndVivaldiAreNamedByTheirFolder(string name, BrowserKind expected) {
        using var folder = new TemporaryFolder();
        Assert.All(BrowserProfile.Find(DataFolder(folder, name)), profile => Assert.Equal(expected, profile.Browser));

        // Opera can also keep its only profile in the data folder itself.
        folder.Write("single/" + name + "/Local State", "{}");
        folder.Write("single/" + name + "/Bookmarks", Chrome);
        BrowserProfile single = Assert.Single(BrowserProfile.Find(folder.At("single/" + name)));
        Assert.Equal((expected, true, 4), (single.Browser, single.IsDefault, single.LoadBookmarks().GetBookmarks().Count));

        // A backup stores the browser by name.
        Assert.Equal(expected, Assert.Single(BrowserBackup.Create(new[] { single }, folder.At("backup.zip")).Profiles).Browser);
    }

    [Fact]
    public void FirefoxProfilesAreListed() {
        using var folder = new TemporaryFolder();
        string elsewhere = folder.At("elsewhere/custom");
        Directory.CreateDirectory(elsewhere);
        folder.Write("Firefox/profiles.ini", $"[Install1]\r\nDefault=Profiles/abc.main\r\nLocked=1\r\n\r\n[Profile0]\r\nName=main\r\nIsRelative=1\r\nPath=Profiles/abc.main\r\n\r\n"
            + $"[Profile1]\r\nName=old\r\nIsRelative=1\r\nPath=Profiles/def.old\r\nDefault=1\r\n\r\n[Profile2]\r\nName=custom\r\nIsRelative=0\r\nPath={elsewhere}\r\n\r\n[Profile3]\r\nName=gone\r\nIsRelative=1\r\nPath=Profiles/gone\r\n");
        folder.Write("Firefox/Profiles/abc.main/compatibility.ini", "[Compatibility]\r\nLastVersion=140.0.1_20260101000000/20260101000000\r\n");
        folder.Write("Firefox/Profiles/def.old/prefs.js", "");
        byte[] backup = File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json"));
        folder.Write("Firefox/Profiles/abc.main/bookmarkbackups/bookmarks-2026-01-01_1_a.json", "damaged");
        folder.Write("Firefox/Profiles/abc.main/bookmarkbackups/bookmarks-2026-03-01_4_b.json", backup);

        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(folder.At("Firefox"));

        Assert.Equal(new[] { ("main", true), ("old", false), ("custom", false) }, profiles.Select(profile => (profile.Name, profile.IsDefault)));
        Assert.Equal((BrowserKind.Firefox, "140.0.1"), (profiles[0].Browser, profiles[0].BrowserVersion));
        Assert.True(Assert.Single(BrowserProfile.Find(folder.At("Firefox/Profiles/abc.main"))).IsDefault);
        OfficeConversionReport? report = null;
        Assert.Equal(3, profiles[0].LoadBookmarks(new BrowserBookmarksLoadOptions { OnReport = value => report = value }).GetBookmarks().Count);
        Assert.Contains("2026-03-01", Assert.Single(report!.Diagnostics).Message);
        Assert.Throws<FileNotFoundException>(() => profiles[1].LoadBookmarks());

        folder.Write("Firefox/installs.ini", "[1]\nDefault=Profiles/def.old\n");
        Assert.Equal(new[] { true, true, false }, BrowserProfile.Find(folder.At("Firefox")).Select(profile => profile.IsDefault));
    }

    [Fact]
    public void AccountBookmarksAreIncludedAndEncryptedOnesAreNamed() {
        using var folder = new TemporaryFolder();
        string data = DataFolder(folder);
        folder.Write("Google/Chrome/User Data/Default/AccountBookmarks", Chrome.Replace("example.org", "account.example"));
        BrowserProfile profile = BrowserProfile.Find(data)[0];
        Assert.Equal(8, profile.LoadBookmarks().GetBookmarks().Count);
        // Six items in each file, and one limit for the load.
        Assert.Equal(8, profile.LoadBookmarks(new BrowserBookmarksLoadOptions { MaxNodes = 12 }).GetBookmarks().Count);
        Assert.Throws<OfficeLimitExceededException>(() => profile.LoadBookmarks(new BrowserBookmarksLoadOptions { MaxNodes = 11 }));

        folder.Write("Google/Chrome/User Data/Default/EncryptedBookmarks2", "v10");
        File.Delete(folder.At("Google/Chrome/User Data/Default/Bookmarks"));
        OfficeConversionReport? report = null;
        Assert.Equal(4, profile.LoadBookmarks(new BrowserBookmarksLoadOptions { OnReport = value => report = value }).GetBookmarks().Count);
        Assert.True(report!.HasLoss);
        File.Delete(folder.At("Google/Chrome/User Data/Default/AccountBookmarks"));
        Assert.Contains("encrypted", Assert.Throws<NotSupportedException>(() => profile.LoadBookmarks()).Message);
    }

    private static BrowserBookmarks Incoming() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Toolbar.AddBookmark("Known", "https://example.com/a?b=1&c=2");
        bookmarks.Menu.AddBookmark("New", "https://new.example/");
        // Chromium has no place for these two, so no plan may promise them.
        bookmarks.Menu.AddSeparator();
        bookmarks.Menu.AddBookmark("Saved search", "place:sort=1");
        return bookmarks;
    }

    private static string[] Files(BrowserProfile profile) => Directory.GetFiles(profile.Path).Select(Path.GetFileName).OrderBy(name => name, StringComparer.Ordinal).ToArray()!;

    [Fact]
    public void AMergeAddsToTheProfileAndKeepsTheOldFile() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        string withSync = Chrome.Substring(0, Chrome.LastIndexOf(',')) + ", \"sync_metadata\": \"secret-token\", \"version\": 1 }";
        folder.Write("Google/Chrome/User Data/Default/Bookmarks", withSync);
        folder.Write("Google/Chrome/User Data/Default/EncryptedBookmarks2", "v10 opaque");

        BrowserRestorePlan plan = profile.PlanRestore(Incoming());

        Assert.Equal(BrowserRestoreMethod.WriteProfile, plan.Method);
        Assert.Equal(new[] { "Bookmarks Menu", "New" }, plan.Changes.Added.Select(node => node.Title));
        Assert.Equal("Known", Assert.Single(plan.Changes.AlreadyPresent).Title);
        Assert.Contains(plan.Diagnostics, diagnostic => diagnostic.Message.StartsWith("This profile syncs", StringComparison.Ordinal));
        Assert.Equal(withSync, File.ReadAllText(folder.At("Google/Chrome/User Data/Default/Bookmarks")));

        BrowserRestoreReport report = plan.Apply();

        Assert.Equal(folder.At("Google/Chrome/User Data/Default/Bookmarks"), report.OutputPath);
        Assert.Equal(new[] { "https://new.example/" }, profile.LoadBookmarks().GetBookmarks().Select(bookmark => bookmark.Url)
            .Except(BrowserTestFiles.Parse(Chrome).GetBookmarks().Select(bookmark => bookmark.Url)));
        Assert.Equal(2, report.KeptFiles.Count);
        Assert.Equal(BrowserTestFiles.Describe(BrowserTestFiles.Parse(Chrome)), BrowserTestFiles.Describe(BrowserBookmarks.Load(report.KeptFiles[0])));
        Assert.Equal("v10 opaque", File.ReadAllText(report.KeptFiles[1]));
        Assert.Equal(3, Files(profile).Length);
        Assert.DoesNotContain(Directory.GetFiles(profile.Path), path => File.ReadAllText(path).Contains("secret-token"));

        BrowserRestoreReport again = profile.PlanRestore(Incoming()).Apply();
        Assert.Null(again.OutputPath);
        Assert.Equal(3, Files(profile).Length);
    }

    [Fact]
    public void AReplaceListsWhatGoesAndStartsAFileWhereThereIsNone() {
        using var folder = new TemporaryFolder();
        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(DataFolder(folder));
        var replace = new BrowserRestoreOptions { Mode = BrowserRestoreMode.Replace };

        BrowserRestorePlan plan = profiles[0].PlanRestore(Incoming(), replace);

        // The same address under another title is another bookmark.
        Assert.Equal(new[] { "Known", "Bookmarks Menu", "New" }, plan.Changes.Added.Select(node => node.Title));
        Assert.Equal(6, plan.Changes.Removed.Count);
        plan.Apply();
        Assert.Equal(new[] { "Known", "New" }, profiles[0].LoadBookmarks().GetBookmarks().Select(bookmark => bookmark.Title));

        BrowserRestorePlan own = profiles[0].PlanRestore(profiles[0].LoadBookmarks(), replace);
        Assert.Empty(own.Changes.Added);
        Assert.Empty(own.Changes.Removed);

        BrowserRestoreReport first = profiles[1].PlanRestore(Incoming()).Apply();
        Assert.Empty(first.KeptFiles);
        Assert.Equal(2, profiles[1].LoadBookmarks().GetBookmarks().Count);
    }

    [Fact]
    public void AProfileInUseOrChangedSinceThePlanIsLeftAlone() {
        using var folder = new TemporaryFolder();
        string data = DataFolder(folder), file = folder.At("Google/Chrome/User Data/Default/Bookmarks"), lockFile = folder.Write("Google/Chrome/User Data/lockfile", "");
        BrowserProfile profile = BrowserProfile.Find(data)[0];
        BrowserRestorePlan plan = profile.PlanRestore(Incoming());

        using (new FileStream(lockFile, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.Contains("Close all its windows", Assert.Throws<InvalidOperationException>(() => plan.Apply()).Message);
        Assert.Equal(Chrome, File.ReadAllText(file));

        File.WriteAllText(file, Chrome + " ");
        Assert.Contains("Plan it again", Assert.Throws<InvalidOperationException>(() => plan.Apply()).Message);
        Assert.Single(Files(profile));

        // A lock file nobody holds is left over from a crash.
        Assert.NotNull(profile.PlanRestore(Incoming()).Apply().OutputPath);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OnlyCurrentAccountBookmarksKeepAnotherOneOut(bool isOutdated) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        string account = folder.Write("Google/Chrome/User Data/Default/AccountBookmarks", Chrome.Replace("example.org", "account.example"));
        folder.Write("Google/Chrome/User Data/Default/EncryptedAccountBookmarks2", "v10");
        if (isOutdated) File.SetLastWriteTimeUtc(account, DateTime.UtcNow.AddHours(-1));
        BrowserBookmarks source = BrowserBookmarks.Create();
        source.Toolbar.AddBookmark("In the account", "http://account.example/x#y");

        Assert.Equal(isOutdated ? 1 : 0, profile.PlanRestore(source).Changes.Added.Count);
    }

    [Theory]
    [InlineData("Chrome/Default/EncryptedBookmarks2", "newer")]
    [InlineData("Chrome/Default/EncryptedBookmarks2", null)]
    [InlineData("Chrome/Default/AccountBookmarks", null)]
    [InlineData("Chrome/Default/EncryptedAccountBookmarks2", "new")]
    [InlineData("Firefox/x.default/bookmarkbackups/bookmarks-2026-03-02.json", "new")]
    [InlineData("Safari/Bookmarks.plist", "new")]
    public void APlanNeedsEveryFileItDependedOn(string file, string? content) {
        using var folder = new TemporaryFolder();
        folder.Write("Chrome/Default/Bookmarks", Chrome);
        folder.Write("Chrome/Default/AccountBookmarks", Chrome.Replace("example.org", "account.example"));
        folder.Write("Chrome/Default/EncryptedBookmarks2", "older");
        folder.Write("Firefox/x.default/prefs.js", "");
        folder.Write("Firefox/x.default/bookmarkbackups/bookmarks-2026-03-01.json", File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json")));
        folder.Write("Safari/Bookmarks.plist", File.ReadAllBytes(BrowserTestFiles.Fixture("safari-binary.plist")));
        string root = folder.At(string.Join("/", file.Split('/').Take(file.StartsWith("Safari", StringComparison.Ordinal) ? 1 : 2)));
        BrowserProfile profile = Assert.Single(BrowserProfile.Find(root));
        var options = new BrowserRestoreOptions { ImportFilePath = folder.At("import.html") };
        BrowserBookmarks known = BrowserBookmarks.Create();
        known.Toolbar.AddBookmark("Known", "https://example.com/a?b=1&c=2");
        BrowserRestorePlan plan = profile.PlanRestore(Incoming(), options), nothing = profile.PlanRestore(known, options);

        if (content == null) File.Delete(folder.At(file));
        else folder.Write(file, content);
        string[] before = Directory.GetFiles(folder.Root, "*", SearchOption.AllDirectories);

        Assert.Contains("Plan it again", Assert.Throws<InvalidOperationException>(() => plan.Apply()).Message);
        Assert.Contains("Plan it again", Assert.Throws<InvalidOperationException>(() => nothing.Apply()).Message);
        Assert.Equal(before, Directory.GetFiles(folder.Root, "*", SearchOption.AllDirectories));
    }

    [Fact]
    public void AFailedRestorePutsEverythingBack() {
        if (!OperatingSystemIsWindows) return;
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        string encrypted = folder.Write("Google/Chrome/User Data/Default/EncryptedBookmarks2", "v10 opaque");
        BrowserRestorePlan plan = profile.PlanRestore(Incoming());

        // Windows doesn't replace a file another program has open, but lets it be read.
        using (new FileStream(folder.At("Google/Chrome/User Data/Default/Bookmarks"), FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert.ThrowsAny<Exception>(() => plan.Apply());

        Assert.Equal(new[] { "Bookmarks", "EncryptedBookmarks2" }, Files(profile));
        Assert.Equal(Chrome, File.ReadAllText(folder.At("Google/Chrome/User Data/Default/Bookmarks")));
        Assert.Equal("v10 opaque", File.ReadAllText(encrypted));
        Assert.NotNull(plan.Apply().OutputPath);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WhatTheBrowserSavesDuringARestoreStays(bool hadBookmarks) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        string path = folder.At("Google/Chrome/User Data/Default/Bookmarks");
        if (!hadBookmarks) File.Delete(path);
        else folder.Write("Google/Chrome/User Data/Default/EncryptedBookmarks2", "v10 opaque");
        BrowserRestorePlan plan = profile.PlanRestore(Incoming());
        string[] before = hadBookmarks ? Files(profile) : new[] { "Bookmarks" };

        ChromiumStore.ReplaceStartingForTests.Value = () => File.WriteAllText(path, "saved by the browser");
        try {
            Exception refused = Assert.ThrowsAny<Exception>(() => plan.Apply());
            if (hadBookmarks) Assert.Contains("Plan it again", refused.Message);
        } finally {
            ChromiumStore.ReplaceStartingForTests.Value = null;
        }

        Assert.Equal("saved by the browser", File.ReadAllText(path));
        Assert.Equal(before, Files(profile));
    }

    [Theory]
    [InlineData(BrowserRestoreMode.Merge)]
    [InlineData(BrowserRestoreMode.Replace)]
    public void APlanNamesWhatTheTopFoldersLose(BrowserRestoreMode mode) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        var options = new BrowserRestoreOptions { Mode = mode };
        Assert.DoesNotContain(profile.PlanRestore(profile.LoadBookmarks(), options).Diagnostics, diagnostic => diagnostic.Message.Contains("top folders"));

        BrowserBookmarks source = BrowserBookmarks.Create();
        source.Toolbar.Added = source.Mobile.Modified = source.ReadingList.Added = new DateTimeOffset(2020, 1, 2, 3, 4, 5, TimeSpan.Zero);
        source.Other.Native = NativeFields.From(NativeFormat.Chromium, new[] {
            new KeyValuePair<string, JsonData>("note", JsonData.CreateString("kept?")), new KeyValuePair<string, JsonData>("empty", JsonData.CreateString("")),
            new KeyValuePair<string, JsonData>("date_last_used", JsonData.CreateString("13442660565509650"))
        });
        Assert.Equal(new[] {
            (OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None, "The browser's top folders keep their own dates (3 items)."),
            (OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission, "The browser's top folders don't take the source's \"note\" field (1 item).")
        }, profile.PlanRestore(source, options).Diagnostics.Where(diagnostic => diagnostic.Message.Contains("top folder")).Select(diagnostic => (diagnostic.Severity, diagnostic.LossKind, diagnostic.Message)));
    }

    [Theory]
    [InlineData(BrowserRestoreMode.Merge, "chrome-159.json", false)]
    [InlineData(BrowserRestoreMode.Replace, "chrome-159.json", false)]
    [InlineData(BrowserRestoreMode.Merge, "edge-159.json", false)]
    [InlineData(BrowserRestoreMode.Replace, "edge-159.json", false)]
    [InlineData(BrowserRestoreMode.Merge, "chrome-159.json", true)]
    [InlineData(BrowserRestoreMode.Replace, "chrome-159.json", true)]
    public void ABackupOfANormalProfileRestoresWhereNoLossIsAllowed(BrowserRestoreMode mode, string target, bool needsImport) {
        using var folder = new TemporaryFolder();
        BrowserBackup.Create(new[] { BrowserProfile.Find(DataFolder(folder))[0] }, folder.At("backup.zip"));
        BrowserBookmarks saved = BrowserBackup.Load(folder.At("backup.zip")).Profiles[0].LoadBookmarks();
        BrowserProfile other = BrowserProfile.Find(DataFolder(folder, "Other/User Data"))[0];
        // Made on another day, with another bookmark.
        string bookmarks = File.ReadAllText(BrowserTestFiles.Fixture(target)).Replace("\"date_added\": \"1344266", "\"date_added\": \"1344255").Replace("example.org", "other.example");
        if (needsImport) File.Delete(folder.Write("Other/User Data/Default/Bookmarks", bookmarks));
        else folder.Write("Other/User Data/Default/Bookmarks", bookmarks);
        if (needsImport) folder.Write("Other/User Data/Default/EncryptedBookmarks2", "v10 opaque");

        BrowserRestorePlan plan = other.PlanRestore(saved, new BrowserRestoreOptions { Mode = mode, LossPolicy = OfficeLossPolicy.Fail, ImportFilePath = folder.At("import.html") });

        Assert.Equal(needsImport ? BrowserRestoreMethod.ImportFile : BrowserRestoreMethod.WriteProfile, plan.Method);
        Assert.Contains(plan.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Information && diagnostic.Message.Contains("their own dates"));
        string written = plan.Apply().OutputPath!;
        Assert.Empty(saved.GetBookmarks().Select(bookmark => bookmark.Url).Except(BrowserBookmarks.Load(written).GetBookmarks().Select(bookmark => bookmark.Url)));
    }

    private static bool OperatingSystemIsWindows => Path.DirectorySeparatorChar == '\\';

    [Fact]
    public void BrowsersThatImportThemselvesGetAFile() {
        using var folder = new TemporaryFolder();
        folder.Write("Firefox/x.default/prefs.js", "");
        folder.Write("Firefox/x.default/bookmarkbackups/bookmarks-2026-03-01.json", File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json")));
        folder.Write("Safari/Bookmarks.plist", File.ReadAllBytes(BrowserTestFiles.Fixture("safari-binary.plist")));
        BrowserProfile firefox = Assert.Single(BrowserProfile.Find(folder.At("Firefox/x.default"))), safari = Assert.Single(BrowserProfile.Find(folder.At("Safari")));
        BrowserBookmarks source = Incoming();
        source.Menu.Remove(source.Menu.Children[2]);
        source.Toolbar.AddBookmark("Has it", "https://example.org/");
        string[] before = Directory.GetFiles(folder.Root, "*", SearchOption.AllDirectories);

        Assert.Contains("ImportFilePath", Assert.Throws<InvalidOperationException>(() => firefox.PlanRestore(source).Apply()).Message);
        Assert.Throws<NotSupportedException>(() => firefox.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("a.json") }));
        Assert.Throws<ArgumentException>(() => firefox.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("Firefox/x.default/a.html") }));

        // Firefox may have lost a bookmark its last backup still has, so nothing is left out.
        BrowserRestorePlan merge = firefox.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("merge.html") });
        Assert.Contains(merge.Diagnostics, diagnostic => diagnostic.Message.Contains("can end up twice. An older copy in the profile has 1 of them"));
        BrowserRestoreReport merged = merge.Apply();
        Assert.Equal(new[] { "Known", "New", "Has it" }.OrderBy(title => title), BrowserBookmarks.Load(merged.OutputPath!).GetBookmarks().Select(bookmark => bookmark.Title).OrderBy(title => title));
        Assert.StartsWith("In Firefox", merged.NextStep);
        Assert.Contains("Import Bookmarks from HTML", merged.NextStep);
        Assert.Contains(merge.Diagnostics, diagnostic => diagnostic.Message.Contains("Don't delete those"));

        BrowserRestorePlan replace = firefox.PlanRestore(source, new BrowserRestoreOptions { Mode = BrowserRestoreMode.Replace, ImportFilePath = folder.At("replace.jsonlz4") });
        Assert.Equal(BrowserRestoreMethod.ImportFile, replace.Method);
        Assert.Contains(replace.Changes.Removed, node => node.Title == "Tagged");
        Assert.Contains(replace.Diagnostics, diagnostic => diagnostic.Message.Contains("deletes all bookmarks"));
        string[] planned = BrowserTestFiles.Describe(source);
        BrowserBookmark late = source.Toolbar.AddBookmark("Added after planning", "https://late.example/");
        BrowserRestoreReport replaced = replace.Apply();
        source.Toolbar.Remove(late);
        Assert.Equal(planned, BrowserTestFiles.Describe(BrowserBookmarks.Load(replaced.OutputPath!)));
        Assert.Equal(planned.Length, replaced.ItemsWritten);

        BrowserRestoreReport toSafari = safari.PlanRestore(source, new BrowserRestoreOptions { ImportFilePath = folder.At("safari.html") }).Apply();
        Assert.Contains(toSafari.Diagnostics, diagnostic => diagnostic.Message.Contains("only the bookmarks the browser is missing") && diagnostic.Message.Contains("Don't delete those"));
        // Only a file with everything may be imported after the old bookmarks are gone, and never without a backup.
        BrowserRestoreReport replaceSafari = safari.PlanRestore(source, new BrowserRestoreOptions { Mode = BrowserRestoreMode.Replace, ImportFilePath = folder.At("safari-replace.html") }).Apply();
        Assert.Equal(3, BrowserBookmarks.Load(replaceSafari.OutputPath!).GetBookmarks().Count);
        Assert.Contains("as a backup and delete them", replaceSafari.NextStep);
        Assert.Contains(replaceSafari.Diagnostics, diagnostic => diagnostic.Message.Contains("as a backup, then delete them"));
        Assert.Equal(new[] { "New", "Has it" }.OrderBy(title => title), BrowserBookmarks.Load(toSafari.OutputPath!).GetBookmarks().Select(bookmark => bookmark.Title).OrderBy(title => title));
        Assert.Equal(before, before.Where(File.Exists));
        Assert.Equal(before.Length + 4, Directory.GetFiles(folder.Root, "*", SearchOption.AllDirectories).Length);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AProfileWhoseNewestBookmarksAreEncryptedGetsAnImportFile(bool hasOutdatedPlainFile) {
        using var folder = new TemporaryFolder();
        string data = DataFolder(folder), plain = folder.At("Google/Chrome/User Data/Default/Bookmarks");
        folder.Write("Google/Chrome/User Data/Default/EncryptedBookmarks2", "v10 opaque");
        if (hasOutdatedPlainFile) File.SetLastWriteTimeUtc(plain, DateTime.UtcNow.AddHours(-1));
        else File.Delete(plain);
        BrowserRestorePlan plan = BrowserProfile.Find(data)[0].PlanRestore(Incoming(), new BrowserRestoreOptions { ImportFilePath = folder.At("import.html") });
        Assert.Equal(BrowserRestoreMethod.ImportFile, plan.Method);
        plan.Apply();
        Assert.Equal(hasOutdatedPlainFile ? new[] { "Bookmarks", "EncryptedBookmarks2" } : new[] { "EncryptedBookmarks2" }, Files(plan.Profile));
        // The browser may have deleted what the outdated file still has, so nothing is left out.
        Assert.Equal(3, BrowserBookmarks.Load(folder.At("import.html")).GetBookmarks().Count);
    }

    [Fact]
    public void ARestoreThatLosesContentCanBeRefused() {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = BrowserProfile.Find(DataFolder(folder))[0];
        BrowserBookmarks source = Incoming();
        source.Toolbar.AddBookmark("Tagged", "https://tagged.example/").Tags.Add("tag");
        BrowserRestorePlan plan = profile.PlanRestore(source, new BrowserRestoreOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Contains(plan.Diagnostics, diagnostic => diagnostic.Message.Contains("no tags"));
        Assert.Throws<OfficeConversionException>(() => plan.Apply());
        Assert.Equal(new[] { "Bookmarks" }, Files(profile));
    }
}
