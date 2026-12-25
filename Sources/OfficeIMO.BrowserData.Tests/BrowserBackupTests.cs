using System.IO.Compression;

namespace OfficeIMO.BrowserData.Tests;

public sealed class BrowserBackupTests {
    private static BrowserBackup Create(TemporaryFolder folder, BrowserBackupOptions? options = null) {
        string chrome = File.ReadAllText(BrowserTestFiles.Fixture("chrome-159.json"));
        folder.Write("Chrome/Local State", "{\"profile\":{\"info_cache\":{\"Default\":{\"name\":\"Home\",\"user_name\":\"someone@example.com\"}}}}");
        folder.Write("Chrome/Default/Bookmarks", chrome.Substring(0, chrome.LastIndexOf(',')) + ", \"sync_metadata\": \"secret-token\", \"version\": 1 }");
        folder.Write("Chrome/Default/Login Data", "secret-password");
        folder.Write("Chrome/Default/Cookies", "secret-cookie");
        folder.Write("Chrome/New/Preferences", "{\"secret\":1}");
        folder.Write("Firefox/x.work/prefs.js", "secret-setting");
        folder.Write("Firefox/x.work/bookmarkbackups/bookmarks-2026-03-01_4_b.json", File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json")));
        string safari = File.ReadAllText(BrowserTestFiles.Fixture("safari.plist"));
        folder.Write("Safari/Bookmarks.plist", safari.Replace("<key>WebBookmarkFileVersion</key>", "<key>Sync</key><dict><key>ServerID</key><string>secret-server</string></dict><key>WebBookmarkFileVersion</key>"));
        return BrowserBackup.Create(new[] { "Chrome", "Firefox/x.work", "Safari" }.SelectMany(name => BrowserProfile.Find(folder.At(name))), folder.At("backup.zip"), options);
    }

    [Fact]
    public void ABackupHoldsOnlyBookmarksAndOpensAgain() {
        using var folder = new TemporaryFolder();
        BrowserBackup created = Create(folder);
        BrowserBackup backup = BrowserBackup.Load(folder.At("backup.zip"));

        Assert.Equal(created.Created, backup.Created);
        Assert.Equal(new[] { (BrowserKind.Chromium, "Home", 4), (BrowserKind.Firefox, "work", 3), (BrowserKind.Safari, "Safari", 3) },
            backup.Profiles.Select(profile => (profile.Browser, profile.Name, profile.BookmarkCount)));
        // The browser's own file is there, with the fields only it has.
        Assert.Contains("019928ea-9986-4ae7-96ef-7c7bac5271cb", BrowserTestFiles.Text(backup.Profiles[0].LoadBookmarks(), BrowserBookmarkFormat.ChromiumJson));
        Assert.Equal(BrowserTestFiles.Describe(BrowserBookmarks.Load(BrowserTestFiles.Fixture("firefox-backup.json"))), BrowserTestFiles.Describe(backup.Profiles[1].LoadBookmarks()));
        Assert.Equal(BrowserTestFiles.Describe(BrowserBookmarks.Load(BrowserTestFiles.Fixture("safari.plist"))), BrowserTestFiles.Describe(backup.Profiles[2].LoadBookmarks()));
        Assert.Contains(backup.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission && diagnostic.Message.Contains("\"New\""));

        using ZipArchive archive = ZipFile.OpenRead(folder.At("backup.zip"));
        Assert.Equal(new[] {
            "manifest.json", "profiles/1/bookmarks.html", "profiles/1/bookmarks.json", "profiles/1/original/Bookmarks", "profiles/2/bookmarks.html", "profiles/2/bookmarks.json",
            "profiles/2/original/bookmarks-2026-03-01_4_b.json", "profiles/3/bookmarks.html", "profiles/3/bookmarks.json"
        }, archive.Entries.Select(entry => entry.FullName).OrderBy(name => name, StringComparer.Ordinal));
        foreach (ZipArchiveEntry entry in archive.Entries) {
            using var reader = new StreamReader(entry.Open());
            string text = reader.ReadToEnd();
            Assert.DoesNotContain("secret", text);
            Assert.DoesNotContain("someone@", text);
            Assert.DoesNotContain(folder.Root.Replace("\\", "\\\\"), text);
        }
    }

    [Fact]
    public void TheMostPortableFormLosesNothingTheModelHas() {
        using var folder = new TemporaryFolder();
        BrowserBackup backup = Create(folder, new BrowserBackupOptions { IncludeOriginalFiles = false });
        Assert.Equal(BrowserTestFiles.Describe(BrowserBookmarks.Load(BrowserTestFiles.Fixture("chrome-159.json"))), BrowserTestFiles.Describe(backup.Profiles[0].LoadBookmarks()));
        Assert.Equal(BrowserTestFiles.Describe(BrowserBookmarks.Load(BrowserTestFiles.Fixture("safari.plist"))), BrowserTestFiles.Describe(backup.Profiles[2].LoadBookmarks()));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AFieldOnlyTheBrowsersOwnFileHoldsIsMissedWithoutIt(bool hasOriginal) {
        using var folder = new TemporaryFolder();
        string chrome = File.ReadAllText(BrowserTestFiles.Fixture("chrome-159.json"));
        folder.Write("Chrome/Default/Bookmarks", chrome.Replace("\"power_bookmark_meta\": \"\"", "\"power_bookmark_meta\": \"mine\""));
        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(folder.At("Chrome/Default"));

        BrowserBackup backup = BrowserBackup.Create(profiles, folder.At("backup.zip"), new BrowserBackupOptions { IncludeOriginalFiles = hasOriginal });

        Assert.Equal(!hasOriginal, backup.Diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission && diagnostic.Message.Contains("meta_info")));
        Exception? refused = Record.Exception(() => BrowserBackup.Create(profiles, folder.At("strict.zip"), new BrowserBackupOptions { IncludeOriginalFiles = hasOriginal, LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(!hasOriginal, refused is OfficeConversionException);
    }

    [Fact]
    public void ABackupRestoresIntoAnotherBrowser() {
        using var folder = new TemporaryFolder();
        BrowserBackup backup = Create(folder);
        folder.Write("Target/Local State", "{}");
        folder.Write("Target/Default/Preferences", "{}");
        BrowserProfile target = Assert.Single(BrowserProfile.Find(folder.At("Target")));
        foreach (BrowserBackupProfile profile in backup.Profiles) target.PlanRestore(profile.LoadBookmarks()).Apply();

        // Firefox's saved search has no meaning in Chromium; one address is in two of the profiles.
        Assert.Equal(4 + 2 + 2, target.LoadBookmarks().GetBookmarks().Count);
    }

    [Fact]
    public void RestoresInQuickSuccessionKeepEveryEarlierFile() {
        using var folder = new TemporaryFolder();
        folder.Write("Target/Local State", "{}");
        folder.Write("Target/Default/Bookmarks", File.ReadAllBytes(BrowserTestFiles.Fixture("chrome-159.json")));
        BrowserProfile target = Assert.Single(BrowserProfile.Find(folder.At("Target")));
        var kept = new HashSet<string>();
        for (int round = 0; round < 60; round++) {
            BrowserBookmarks source = BrowserBookmarks.Create();
            source.Other.AddBookmark("Round", "https://example.com/" + round);
            kept.Add(Assert.Single(target.PlanRestore(source).Apply().KeptFiles));
        }
        Assert.Equal(60, kept.Count(File.Exists));
    }

    [Theory]
    [InlineData("changed")]
    [InlineData("missing")]
    [InlineData("extra")]
    [InlineData("outside")]
    [InlineData("newer")]
    [InlineData("repeated")]
    [InlineData("unnamed")]
    public void AChangedBackupIsRefused(string change) {
        using var folder = new TemporaryFolder();
        Create(folder);
        using (ZipArchive archive = ZipFile.Open(folder.At("backup.zip"), ZipArchiveMode.Update)) {
            const string file = "profiles/1/bookmarks.json";
            if (change is "changed" or "missing") archive.GetEntry(file)!.Delete();
            if (change is "changed" or "extra" or "outside") {
                using var writer = new StreamWriter(archive.CreateEntry(change == "changed" ? file : change == "extra" ? "profiles/1/more.txt" : "../outside.txt").Open());
                writer.Write("{}");
            }
            if (change is "newer" or "repeated" or "unnamed") {
                string manifest;
                using (var reader = new StreamReader(archive.GetEntry("manifest.json")!.Open())) manifest = reader.ReadToEnd();
                archive.GetEntry("manifest.json")!.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("manifest.json").Open());
                const string original = "\"profiles/1/original/Bookmarks\"";
                writer.Write(change == "newer" ? manifest.Replace("\"version\":1", "\"version\":2") : change == "unnamed" ? manifest.Replace("\"bookmarks\":\"profiles/1/bookmarks.json\",", "") : manifest.Replace($"[{original}]", $"[{original},{original}]"));
            }
        }
        Exception failure = Assert.ThrowsAny<Exception>(() => BrowserBackup.Load(folder.At("backup.zip")));
        Assert.IsType(change == "newer" ? typeof(NotSupportedException) : typeof(OfficeInvalidFileException), failure);
    }

    [Theory]
    [InlineData("damaged")]
    [InlineData("without folders")]
    [InlineData("encrypted")]
    [InlineData("older and empty")]
    public void BookmarksThatCannotBeReadAreNotAnEmptySet(string problem) {
        using var folder = new TemporaryFolder();
        BrowserProfile profile = HistoryFiles.Profile(folder, BrowserKind.Chromium);
        if (problem != "encrypted") folder.Write("Chromium/Default/Bookmarks", problem switch { "damaged" => "{", "without folders" => "{\"roots\":{}}", _ => BrowserTestFiles.Text(BrowserBookmarks.Create(), BrowserBookmarkFormat.ChromiumJson) });
        if (problem is "encrypted" or "older and empty") folder.Write("Chromium/Default/EncryptedBookmarks2", "v10 opaque");
        if (problem == "older and empty") File.SetLastWriteTimeUtc(folder.At("Chromium/Default/Bookmarks"), DateTime.UtcNow.AddHours(-1));
        Assert.Throws<InvalidOperationException>(() => BrowserBackup.Create(new[] { profile }, folder.At("none.zip")));

        BrowserBackup.Create(new[] { profile }, folder.At("backup.zip"), new BrowserBackupOptions { History = new BrowserHistoryLoadOptions() });
        BrowserBackup backup = BrowserBackup.Load(folder.At("backup.zip"));

        BrowserBackupProfile saved = Assert.Single(backup.Profiles);
        Assert.False(saved.HasBookmarks);
        Assert.Throws<InvalidOperationException>(() => saved.LoadBookmarks());
        Assert.Contains(backup.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission && diagnostic.Message.Contains("aren't in the backup"));
        using (BrowserHistory history = saved.LoadHistory()) Assert.Equal(4, history.GetVisits().Count());
        using ZipArchive archive = ZipFile.OpenRead(folder.At("backup.zip"));
        Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("bookmarks"));
    }

    [Fact]
    public void AnEmptySetComesBackAndThePlanSaysWhatThatRemoves() {
        using var folder = new TemporaryFolder();
        folder.Write("Empty/Default/Bookmarks", BrowserTestFiles.Text(BrowserBookmarks.Create(), BrowserBookmarkFormat.ChromiumJson));
        folder.Write("Full/Default/Bookmarks", File.ReadAllBytes(BrowserTestFiles.Fixture("chrome-159.json")));
        folder.Write("Firefox/prefs.js", "");
        BrowserProfile full = Assert.Single(BrowserProfile.Find(folder.At("Full/Default"))), firefox = Assert.Single(BrowserProfile.Find(folder.At("Firefox")));
        BrowserBackupProfile saved = Assert.Single(BrowserBackup.Create(BrowserProfile.Find(folder.At("Empty/Default")), folder.At("backup.zip")).Profiles);
        Assert.True(saved.HasBookmarks);
        BrowserBookmarks empty = saved.LoadBookmarks();
        Assert.Empty(empty.GetBookmarks());

        BrowserRestorePlan plan = full.PlanRestore(empty, new BrowserRestoreOptions { Mode = BrowserRestoreMode.Replace });
        Assert.Contains(plan.Diagnostics, diagnostic => diagnostic.Message.Contains("removes everything the profile has: " + plan.Changes.Removed.Count));
        Assert.DoesNotContain(full.PlanRestore(empty).Diagnostics, diagnostic => diagnostic.Message.Contains("removes everything"));
        plan.Apply();
        Assert.Empty(full.LoadBookmarks().GetBookmarks());
        Assert.Contains(firefox.PlanRestore(empty, new BrowserRestoreOptions { Mode = BrowserRestoreMode.Replace }).Diagnostics, diagnostic => diagnostic.Message.Contains("leaves Firefox without any"));
    }

    [Fact]
    public void ACopyOfTheOptionsCanStillBeChanged() {
        var options = new BrowserBackupOptions { History = new BrowserHistoryLoadOptions { Hosts = { "https://not-a-host/" }, MaxInputBytes = -1 } };
        BrowserBackupOptions copy = options.Clone();
        copy.History!.Hosts.Clear();
        copy.History.Hosts.Add("example.com");
        copy.History.MaxInputBytes = 1_000_000;
        Assert.Equal("https://not-a-host/", Assert.Single(options.History!.Hosts));
        copy.Validate();
        Assert.Throws<ArgumentOutOfRangeException>(() => options.Validate());
    }

    [Fact]
    public void ABackupThatWouldMissAProfileCanBeRefused() {
        using var folder = new TemporaryFolder();
        Assert.Throws<OfficeConversionException>(() => Create(folder, new BrowserBackupOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.False(File.Exists(folder.At("backup.zip")));
        Assert.Throws<InvalidOperationException>(() => BrowserBackup.Create(BrowserProfile.Find(folder.At("Chrome/New")), folder.At("backup.zip")));
        folder.Write("backup.zip", "kept");
        Assert.Throws<IOException>(() => Create(folder, new BrowserBackupOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
        Assert.Equal("kept", File.ReadAllText(folder.At("backup.zip")));
    }
}
