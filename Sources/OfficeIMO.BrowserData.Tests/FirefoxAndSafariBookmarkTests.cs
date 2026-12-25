using OfficeIMO.Json;

namespace OfficeIMO.BrowserData.Tests;

public sealed class FirefoxAndSafariBookmarkTests {
    [Fact]
    public void AFirefoxBackupComesBackWithEveryField() {
        string path = BrowserTestFiles.Fixture("firefox-backup.json");
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(path);

        Assert.Equal(BrowserBookmarkFormat.FirefoxJson, bookmarks.SourceFormat);
        BrowserBookmark tagged = Assert.IsType<BrowserBookmark>(bookmarks.Menu.Children[0]);
        Assert.Equal(new[] { "news", "work" }, tagged.Tags);
        Assert.Equal("tg", tagged.Keyword);
        Assert.Equal(new DateTimeOffset(2026, 2, 25, 6, 13, 20, TimeSpan.Zero).AddTicks(1234560), tagged.Added);
        Assert.IsType<BrowserBookmarkSeparator>(bookmarks.Menu.Children[1]);
        Assert.Equal("An old description", bookmarks.GetBookmarks()[2].Description);
        Assert.Equal("Zażółć", Assert.Single(bookmarks.Toolbar.Children).Title);

        BrowserBookmarks saved = BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.FirefoxJsonLz4);
        Assert.Equal(BrowserTestFiles.Describe(bookmarks), BrowserTestFiles.Describe(saved));
        string text = BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.FirefoxJson);
        foreach (string kept in new[] { "\"aBcDeFgHiJk1\"", "\"postData\":\"q=%s\"", "https://example.com/favicon.ico", "bookmarkProperties/description" }) Assert.Contains(kept, text);
        Assert.Empty(BrowserTestFiles.Report(bookmarks, BrowserBookmarkFormat.FirefoxJson).Diagnostics);
    }

    [Fact]
    public void ACompressedBackupIsReadAsMozillaDefinesIt() {
        // Built by hand from the LZ4 block format: one sequence of literals, then a match of 529 bytes that repeats the eight spaces before it.
        byte[] json = File.ReadAllBytes(BrowserTestFiles.Fixture("firefox-backup.json"));
        int literals = json.Length;
        var block = new List<byte> { 0xFF };
        int rest = literals + 8 - 15;
        for (; rest >= 255; rest -= 255) block.Add(255);
        block.Add((byte)rest);
        block.AddRange(json);
        block.AddRange(Enumerable.Repeat((byte)' ', 8));
        block.AddRange(new byte[] { 8, 0, 255, 255, 0, 0x50, 32, 32, 32, 32, 32 });
        int size = literals + 8 + 529 + 5;
        byte[] file = Encoding.ASCII.GetBytes("mozLz40\0").Concat(new[] { (byte)size, (byte)(size >> 8), (byte)(size >> 16), (byte)(size >> 24) }).Concat(block).ToArray();

        BrowserBookmarks bookmarks = BrowserBookmarks.Load(new MemoryStream(file));

        Assert.Equal(BrowserBookmarkFormat.FirefoxJsonLz4, bookmarks.SourceFormat);
        Assert.Equal(BrowserTestFiles.Describe(BrowserBookmarks.Load(BrowserTestFiles.Fixture("firefox-backup.json"))), BrowserTestFiles.Describe(bookmarks));
        // The stated size counts, before anything is unpacked.
        Assert.Equal(nameof(BrowserBookmarksLoadOptions.MaxInputBytes),
            Assert.Throws<OfficeLimitExceededException>(() => BrowserBookmarks.Load(new MemoryStream(file), new BrowserBookmarksLoadOptions { MaxInputBytes = size - 1 })).LimitName);
        file[11] = 0x7F;
        Assert.Throws<OfficeInvalidFileException>(() => BrowserBookmarks.Load(new MemoryStream(file), new BrowserBookmarksLoadOptions { MaxInputBytes = long.MaxValue }));
        // Enough content for a size no array can have.
        Array.Resize(ref file, 9_000_000);
        file[11] = 0x80;
        Assert.Throws<OfficeInvalidFileException>(() => BrowserBookmarks.Load(new MemoryStream(file), new BrowserBookmarksLoadOptions { MaxInputBytes = long.MaxValue }));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("A new description")]
    public void AChangedDescriptionReplacesTheOldAnnotation(string? description) {
        string json = File.ReadAllText(BrowserTestFiles.Fixture("firefox-backup.json"));
        int note = json.IndexOf("bookmarkProperties/description", StringComparison.Ordinal), start = json.LastIndexOf('{', note);
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(json.Insert(start, "{\"name\":\"other/note\",\"value\":\"kept\"},"));
        bookmarks.GetBookmarks()[2].Description = description;

        Assert.Equal(description, BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.FirefoxJson).GetBookmarks()[2].Description);
        string saved = BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.FirefoxJson);
        Assert.DoesNotContain("An old description", saved);
        Assert.Contains("other/note", saved);
    }

    [Fact]
    public void AFirefoxBackupHoldsTheWholeModel() {
        BrowserBookmarks sample = BrowserTestFiles.Sample();
        Assert.Equal(BrowserTestFiles.Describe(sample), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(sample, BrowserBookmarkFormat.FirefoxJson)));
        JsonData root = JsonData.Parse(BrowserTestFiles.Text(sample, BrowserBookmarkFormat.FirefoxJson));
        Assert.True(root.TryGetProperty("children", out JsonData roots));
        Assert.Equal(new[] { "menu________", "toolbar_____", "unfiled_____", "mobile______" }, roots.Items.Select(item => item.TryGetProperty("guid", out JsonData guid) ? guid.GetString() : ""));
    }

    [Fact]
    public void TagFoldersOfOldBackupsBecomeTags() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse("""
            {"root":"placesRoot","children":[
             {"root":"bookmarksMenuFolder","children":[{"title":"A","type":"text/x-moz-place","uri":"https://example.com/"}]},
             {"root":"tagsFolder","children":[{"title":"old tag","type":"text/x-moz-place-container","children":[{"type":"text/x-moz-place","uri":"https://example.com/"}]}]}]}
            """);
        Assert.Equal("old tag", Assert.Single(Assert.Single(bookmarks.GetBookmarks()).Tags));
    }

    // The binary file is the XML one converted by plutil on macOS.
    [Theory]
    [InlineData("safari.plist")]
    [InlineData("safari-binary.plist")]
    public void SafariBookmarksAreRead(string name) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(BrowserTestFiles.Fixture(name));

        Assert.Equal(BrowserBookmarkFormat.SafariPropertyList, bookmarks.SourceFormat);
        Assert.Equal(new[] {
            "toolbar/Zażółć & co -> https://example.com/a?b=1&c=2|||||", "toolbar/Empty/||", "other/Projects/||", "other/Projects/Nested -> https://nested.example/|||||",
            "reading/Later -> https://example.org/later|2026-03-01T10:20:30.0000000+00:00||||A preview"
        }, BrowserTestFiles.Describe(bookmarks));
        Assert.Throws<NotSupportedException>(() => bookmarks.Save());
        Assert.Throws<NotSupportedException>(() => bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.SafariPropertyList }));
    }

    [Fact]
    public void DamagedPropertyListsAreRefused() {
        byte[] file = File.ReadAllBytes(BrowserTestFiles.Fixture("safari-binary.plist"));
        // Every single changed byte either still reads or is reported as a damaged file.
        for (int index = 0; index < file.Length; index++) {
            byte old = file[index];
            foreach (byte value in new byte[] { 0, 0xFF, (byte)(old + 1) }) {
                file[index] = value;
                Exception? failure = Record.Exception(() => BrowserBookmarks.Load(new MemoryStream(file), new BrowserBookmarksLoadOptions { Format = BrowserBookmarkFormat.SafariPropertyList, MaxNodes = 100 }));
                Assert.True(failure is null or OfficeInvalidFileException or OfficeLimitExceededException, $"Byte {index} = {value}: {failure}");
            }
            file[index] = old;
        }
        // An offset table this far away overflows a sum.
        for (int index = 0; index < 8; index++) file[file.Length - 8 + index] = (byte)(index == 0 ? 0x7F : 0xFF);
        Assert.Throws<OfficeInvalidFileException>(() => BrowserBookmarks.Load(new MemoryStream(file)));
    }

    [Fact]
    public void APropertyListThatRefersToItselfEnds() {
        // Object 0 is an array whose eight items are all object 0.
        var file = new List<byte>(Encoding.ASCII.GetBytes("bplist00")) { 0xA8 };
        file.AddRange(new byte[8]);
        file.Add(8);
        file.AddRange(new byte[] { 0, 0, 0, 0, 0, 0, 1, 1 });
        file.AddRange(new byte[] { 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 17 });
        Assert.Throws<OfficeInvalidFileException>(() => BrowserBookmarks.Load(new MemoryStream(file.ToArray())));
    }
}
