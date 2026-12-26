using OfficeIMO.Json;
using OfficeIMO.Opml;

namespace OfficeIMO.BrowserData.Tests;

public sealed class BookmarkModelTests {
    [Fact]
    public void MergingAddsOnlyWhatIsMissingAndAddsNothingTwice() {
        BrowserBookmarks target = BrowserBookmarks.Create();
        target.Toolbar.AddFolder("News").AddBookmark("Mine", "HTTPS://Example.com:443");
        BrowserBookmarks source = BrowserBookmarks.Create();
        BrowserBookmarkFolder news = source.Toolbar.AddFolder("News");
        news.AddBookmark("Theirs", "https://example.com/");
        news.AddBookmark("Added", "https://example.com/added");
        news.AddSeparator();
        source.Other.AddFolder("Only known").AddBookmark("Again", "https://EXAMPLE.com");
        source.Other.AddFolder("Same name").AddBookmark("One", "https://one.example/");
        BrowserBookmarkFolder second = source.Other.AddFolder("Same name");
        second.AddSeparator();
        second.AddBookmark("Two", "https://two.example/");
        source.Other.AddFolder("Empty");

        BrowserBookmarkChanges first = target.Merge(source);

        string[] merged = BrowserTestFiles.Describe(target);
        Assert.Equal(new[] {
            "toolbar/News/||", "toolbar/News/Mine -> HTTPS://Example.com:443|||||", "toolbar/News/Added -> https://example.com/added|||||",
            "other/Same name/||", "other/Same name/One -> https://one.example/|||||", "other/Same name/||", "other/Same name/---||", "other/Same name/Two -> https://two.example/|||||", "other/Empty/||"
        }, merged);
        Assert.Equal(new[] { "Theirs", "Again" }, first.AlreadyPresent.Select(bookmark => bookmark.Title));
        Assert.Equal(7, first.Added.Count);
        Assert.Empty(target.Merge(source).Added);
        Assert.Equal(merged, BrowserTestFiles.Describe(target));
    }

    [Theory]
    [InlineData("https://Example.com", "HTTPS://example.com:443/", true)]
    [InlineData("http://user@example.com:80/a", "http://user@EXAMPLE.com/a", true)]
    [InlineData("http://example.com/", "https://example.com/", false)]
    [InlineData("http://", "http://@", false)]
    [InlineData("https://example.com/A", "https://example.com/a", false)]
    [InlineData("https://example.com/#a", "https://example.com/", false)]
    [InlineData("https://example.com/?a", "https://example.com/?b", false)]
    [InlineData("javascript:A()", "javascript:a()", false)]
    [InlineData("https://example.com/a", "https://example.com/a\u00A0", false)]
    public void DuplicatesAreAddressesThatLeadToTheSamePlace(string first, string second, bool same) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Toolbar.AddBookmark("First", first);
        bookmarks.Other.AddFolder("Folder").AddBookmark("Second", second);
        IReadOnlyList<BrowserBookmarkDuplicate> duplicates = bookmarks.FindDuplicates();
        if (same) Assert.Equal(new[] { "First", "Second" }, Assert.Single(duplicates).Bookmarks.Select(bookmark => bookmark.Title));
        else Assert.Empty(duplicates);
    }

    [Fact]
    public void ACsvTableCannotRunFormulas() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        BrowserBookmark bookmark = bookmarks.Toolbar.AddFolder("a/b").AddBookmark("=HYPERLINK(\"http://example.com\")", "https://example.com/");
        bookmark.Added = new DateTimeOffset(2026, 2, 3, 4, 5, 6, TimeSpan.Zero);
        bookmark.Tags.Add("one");
        bookmark.Tags.Add("two");
        bookmarks.Other.AddFolder("Empty");

        Assert.Equal("\uFEFFFolder,Title,Url,Added,Modified,Tags,Keyword,Description\r\n"
            + "Bookmarks bar/a\\/b,\"'=HYPERLINK(\"\"http://example.com\"\")\",https://example.com/,2026-02-03T04:05:06Z,,\"one, two\",,\r\n",
            BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.Csv));
        Assert.Equal(new[] { OfficeConversionLossKind.Approximation, OfficeConversionLossKind.Omission },
            BrowserTestFiles.Report(bookmarks, BrowserBookmarkFormat.Csv).Diagnostics.Select(diagnostic => diagnostic.LossKind));
    }

    [Fact]
    public void AMarkdownListHasNoMarkupOfItsSource() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        BrowserBookmarkFolder folder = bookmarks.Toolbar.AddFolder("**Bold**\n# Heading");
        folder.AddBookmark("[x](javascript:alert(1)) <b>", "https://example.com/a b?<c>");
        folder.AddBookmark("Copy", "https://example.com/?q=&copy;");
        folder.AddBookmark("Script", "javascript:alert(`1`)");
        folder.AddBookmark("", "data:text/html,<script>");

        Assert.Equal("""
            # Bookmarks

            ## Bookmarks bar

            - **\*\*Bold\*\* \# Heading**
              - [\[x\]\(javascript\:alert\(1\)\) \<b\>](<https://example.com/a%20b?\<c\>>)
              - [Copy](<https://example.com/?q=&amp;copy;>)
              - Script `` javascript:alert(`1`) ``
              - data\:text/html,\<script\> ` data:text/html,<script> `

            """.Replace("\r\n", "\n"), BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.Markdown));
    }

    [Fact]
    public void AnOpmlOutlineOpensWithItsLinks() {
        OpmlDocument outline = OpmlDocument.Load(new MemoryStream(BrowserTestFiles.Sample().ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.Opml })));
        Assert.True(outline.Validate().IsValid);
        OpmlOutline toolbar = outline.Outlines[0];
        OpmlOutline first = toolbar.Children[0];
        Assert.Equal(("Example & <b>site</b>", "link", "https://example.com/a?b=1&c=\"2\"", "news,work", "Tue, 03 Feb 2026 04:05:06 GMT"),
            (first.Text, first.Type, first.Url, first.Category, first.Created));
        Assert.Null(toolbar.Children[1].Children[0].Type);
        Assert.Equal(new[] { "Bookmarks bar", "Bookmarks Menu", "Other bookmarks", "Mobile bookmarks", "Reading List" }, outline.Outlines.Select(root => root.Text));
    }

    [Fact]
    public void TextThatIsNotValidUnicodeStillSaves() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Toolbar.AddBookmark("a\uD800b\0", "https://example.com/\uDC00");
        foreach (BrowserBookmarkFormat format in new[] { BrowserBookmarkFormat.ChromiumJson, BrowserBookmarkFormat.FirefoxJsonLz4 })
            Assert.Equal("a\uFFFDb\0", BrowserTestFiles.Reopen(bookmarks, format).GetBookmarks()[0].Title);
        Assert.Equal("a\uFFFDb", BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.NetscapeHtml).GetBookmarks()[0].Title);
        Assert.Contains("Control characters", Assert.Single(BrowserTestFiles.Report(bookmarks, BrowserBookmarkFormat.NetscapeHtml).Diagnostics).Message);
        Assert.NotEmpty(bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.Opml }));
    }

    // Every value of the model, on the item it's set on. The lists say which of them a format loses.
    private static readonly Dictionary<string, Action<BrowserBookmarks>> Values = new() {
        ["bookmark added"] = static bookmarks => bookmarks.Toolbar.Children[0].Added = Date,
        ["bookmark modified"] = static bookmarks => bookmarks.Toolbar.Children[0].Modified = Date,
        ["bookmark early date"] = static bookmarks => bookmarks.Toolbar.Children[0].Added = Date.AddYears(-100),
        ["bookmark field"] = static bookmarks => bookmarks.Toolbar.Children[0].Native = Foreign,
        ["tags"] = static bookmarks => ((BrowserBookmark)bookmarks.Toolbar.Children[0]).Tags.Add("tag"),
        ["keyword"] = static bookmarks => ((BrowserBookmark)bookmarks.Toolbar.Children[0]).Keyword = "key",
        ["description"] = static bookmarks => ((BrowserBookmark)bookmarks.Toolbar.Children[0]).Description = "text",
        ["folder added"] = static bookmarks => bookmarks.Toolbar.Children[1].Added = Date,
        ["folder modified"] = static bookmarks => bookmarks.Toolbar.Children[1].Modified = Date,
        ["folder field"] = static bookmarks => bookmarks.Toolbar.Children[1].Native = Foreign,
        ["empty folder"] = static bookmarks => bookmarks.Toolbar.AddFolder("Empty"),
        ["folder with a separator"] = static bookmarks => bookmarks.Toolbar.AddFolder("Line").AddSeparator(),
        ["separator"] = static bookmarks => bookmarks.Toolbar.AddSeparator(),
        ["separator date"] = static bookmarks => bookmarks.Toolbar.AddSeparator().Added = Date,
        ["toolbar title"] = static bookmarks => bookmarks.Toolbar.Title = "Favorites",
        ["toolbar added"] = static bookmarks => bookmarks.Toolbar.Added = Date,
        ["toolbar modified"] = static bookmarks => bookmarks.Toolbar.Modified = Date,
        ["toolbar field"] = static bookmarks => bookmarks.Toolbar.Native = Foreign,
        ["other title"] = static bookmarks => bookmarks.Other.Title = "Weitere",
        ["other added"] = static bookmarks => bookmarks.Other.Added = Date,
        ["empty top folder title"] = static bookmarks => bookmarks.Menu.Title = "Speisekarte"
    };

    private static readonly DateTimeOffset Date = new(2026, 2, 3, 4, 5, 6, TimeSpan.Zero);

    // No browser writes this field, and its zero may mean something.
    private static NativeFields Foreign => NativeFields.From(NativeFormat.Html + 100, new[] { new KeyValuePair<string, JsonData>("data-count", JsonData.CreateNumber(0L)) })!;

    [Theory]
    [InlineData(BrowserBookmarkFormat.NetscapeHtml, "bookmark early date;bookmark field;folder field;separator date;toolbar field;other title;other added;empty top folder title")]
    [InlineData(BrowserBookmarkFormat.ChromiumJson, "bookmark modified;bookmark field;tags;keyword;description;folder field;folder with a separator;separator;separator date;toolbar field;empty top folder title")]
    // Firefox doesn't show descriptions, so they count as lost although the file keeps them.
    [InlineData(BrowserBookmarkFormat.FirefoxJson, "bookmark early date;bookmark field;description;folder field;toolbar field")]
    [InlineData(BrowserBookmarkFormat.FirefoxJsonLz4, "bookmark early date;bookmark field;description;folder field;toolbar field")]
    [InlineData(BrowserBookmarkFormat.Csv, "bookmark field;folder added;folder modified;folder field;empty folder;folder with a separator;separator;separator date;toolbar added;toolbar modified;toolbar field;other added;empty top folder title")]
    [InlineData(BrowserBookmarkFormat.Markdown, "bookmark added;bookmark modified;bookmark early date;bookmark field;tags;keyword;folder added;folder modified;folder field;folder with a separator;separator;separator date;toolbar added;toolbar modified;toolbar field;other added;empty top folder title")]
    [InlineData(BrowserBookmarkFormat.Opml, "bookmark modified;bookmark field;keyword;folder modified;folder field;folder with a separator;separator;separator date;toolbar modified;toolbar field;empty top folder title")]
    public void EveryLostValueIsReportedAndEveryOtherComesBack(BrowserBookmarkFormat format, string lost) {
        var reported = new List<string>();
        foreach (KeyValuePair<string, Action<BrowserBookmarks>> value in Values) {
            BrowserBookmarks bookmarks = BrowserBookmarks.Create();
            bookmarks.Toolbar.AddBookmark("Bookmark", "https://example.com/");
            bookmarks.Toolbar.AddFolder("Folder").AddBookmark("Inside", "https://example.com/inside");
            bookmarks.Other.AddBookmark("Other", "https://example.com/other");
            Assert.False(BrowserTestFiles.Report(bookmarks, format).HasLoss);
            value.Value(bookmarks);
            if (BrowserTestFiles.Report(bookmarks, format).HasLoss) reported.Add(value.Key);
            else if (format is BrowserBookmarkFormat.NetscapeHtml or BrowserBookmarkFormat.ChromiumJson or BrowserBookmarkFormat.FirefoxJson or BrowserBookmarkFormat.FirefoxJsonLz4)
                Assert.Equal(Everything(bookmarks), Everything(BrowserTestFiles.Reopen(bookmarks, format)));
        }
        Assert.Equal(lost.Split(';').OrderBy(name => name, StringComparer.Ordinal), reported.OrderBy(name => name, StringComparer.Ordinal));

        static string[] Everything(BrowserBookmarks bookmarks) =>
            bookmarks.Roots.Select(root => $"{root.Title}|{root.Added:O}|{root.Modified:O}").Concat(BrowserTestFiles.Describe(bookmarks)).ToArray();
    }

    [Theory]
    [InlineData(BrowserBookmarkFormat.Csv, true)]
    [InlineData(BrowserBookmarkFormat.Opml, true)]
    [InlineData(BrowserBookmarkFormat.ChromiumJson, false)]
    [InlineData(BrowserBookmarkFormat.FirefoxJson, false)]
    public void OnlyTextHoldsTheFirstDate(BrowserBookmarkFormat format, bool isHeld) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Toolbar.AddBookmark("Bookmark", "https://example.com/").Added =
            format == BrowserBookmarkFormat.FirefoxJson ? new DateTimeOffset(1970, 1, 1, 0, 0, 0, TimeSpan.Zero) : format == BrowserBookmarkFormat.ChromiumJson ? new DateTimeOffset(1601, 1, 1, 0, 0, 0, TimeSpan.Zero) : DateTimeOffset.MinValue;
        Assert.Equal(!isHeld, BrowserTestFiles.Report(bookmarks, format).HasLoss);
    }

    [Fact]
    public void ACancelledSaveWritesNothing() {
        foreach (BrowserBookmarkFormat format in new[] { BrowserBookmarkFormat.NetscapeHtml, BrowserBookmarkFormat.ChromiumJson, BrowserBookmarkFormat.FirefoxJson, BrowserBookmarkFormat.Csv, BrowserBookmarkFormat.Markdown, BrowserBookmarkFormat.Opml })
            Assert.ThrowsAny<OperationCanceledException>(() => BrowserBookmarks.Create().ToBytes(new BrowserBookmarksSaveOptions { Format = format }, new CancellationToken(canceled: true)));
    }

    public static TheoryData<string> DamagedFiles => new() { "chrome-159.json", "edge-159.json", "firefox-backup.json", "safari.plist", "safari-binary.plist", "html", "jsonlz4", "backup" };

    [Theory]
    [MemberData(nameof(DamagedFiles))]
    public void DamageGivesOnlyTheDocumentedErrors(string name) {
        using var folder = new TemporaryFolder();
        byte[] file = name switch {
            "html" => BrowserTestFiles.Sample().ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.NetscapeHtml }),
            "jsonlz4" => BrowserTestFiles.Sample().ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.FirefoxJsonLz4 }),
            "backup" => Backup(folder),
            _ => File.ReadAllBytes(BrowserTestFiles.Fixture(name))
        };
        var random = new Random(4843);
        for (int round = 0; round < 1500; round++) {
            byte[] damaged = round % 5 == 0 ? file.Take(random.Next(file.Length)).ToArray() : (byte[])file.Clone();
            for (int change = round % 5 == 0 ? 0 : random.Next(1, 12); change > 0; change--) {
                int at = random.Next(damaged.Length);
                damaged[at] = random.Next(3) switch { 0 => (byte)(damaged[at] ^ 1 << random.Next(8)), 1 => 0xFF, _ => (byte)random.Next(256) };
            }
            Exception? failure = Record.Exception(() => {
                if (name != "backup") BrowserBookmarks.Load(new MemoryStream(damaged), new BrowserBookmarksLoadOptions { MaxInputBytes = 10_000_000 });
                else foreach (BrowserBackupProfile profile in BrowserBackup.Load(new MemoryStream(damaged), new BrowserBackupLoadOptions { MaxExpandedBytes = 10_000_000 }).Profiles) profile.LoadBookmarks();
            });
            Assert.True(failure is null or OfficeInvalidFileException or OfficeLimitExceededException or NotSupportedException, $"Round {round}: {failure}");
        }

        static byte[] Backup(TemporaryFolder folder) {
            folder.Write("Chrome/Default/Bookmarks", File.ReadAllBytes(BrowserTestFiles.Fixture("chrome-159.json")));
            BrowserBackup.Create(BrowserProfile.Find(folder.At("Chrome/Default")), folder.At("backup.zip"));
            return File.ReadAllBytes(folder.At("backup.zip"));
        }
    }

    public static TheoryData<BrowserBookmarkFormat> ReadableFormats => new() {
        BrowserBookmarkFormat.NetscapeHtml, BrowserBookmarkFormat.ChromiumJson, BrowserBookmarkFormat.FirefoxJson, BrowserBookmarkFormat.FirefoxJsonLz4
    };

    [Theory]
    [MemberData(nameof(ReadableFormats))]
    public void DeepFoldersComeBack(BrowserBookmarkFormat format) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        BrowserBookmarkFolder folder = bookmarks.Toolbar;
        for (int level = 1; level < 90; level++) folder = folder.AddFolder("Level");
        folder.AddBookmark("Deepest", "https://example.com/");
        Assert.Equal(BrowserTestFiles.Describe(bookmarks), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(bookmarks, format)));
    }

    [Fact]
    public void ATableOfRepeatedFolderNamesStopsAtTheOutputLimit() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        BrowserBookmarkFolder folder = bookmarks.Toolbar.AddFolder(new string('n', 1_000_000));
        // Four gigabytes when written in full.
        for (int index = 0; index < 4_000; index++) folder.AddBookmark("", "https://example.com/");
        Assert.Throws<OfficeLimitExceededException>(() => bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.Csv, MaxOutputBytes = 5_000_000 }));
    }

    [Theory]
    [MemberData(nameof(ReadableFormats))]
    public void EveryReaderKeepsItsLimits(BrowserBookmarkFormat format) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Toolbar.AddFolder("1").AddFolder("2").AddBookmark("3", "https://example.com/");
        byte[] file = bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = format });
        BrowserBookmarks Load(BrowserBookmarksLoadOptions options) => BrowserBookmarks.Load(new MemoryStream(file), options);

        Assert.Single(Load(new BrowserBookmarksLoadOptions { MaxDepth = 3, MaxNodes = 3 }).GetBookmarks());
        Assert.Equal(nameof(BrowserBookmarksLoadOptions.MaxDepth), Assert.Throws<OfficeLimitExceededException>(() => Load(new BrowserBookmarksLoadOptions { MaxDepth = 2 })).LimitName);
        Assert.Equal(nameof(BrowserBookmarksLoadOptions.MaxNodes), Assert.Throws<OfficeLimitExceededException>(() => Load(new BrowserBookmarksLoadOptions { MaxNodes = 2 })).LimitName);
        Assert.Equal(nameof(BrowserBookmarksLoadOptions.MaxInputBytes), Assert.Throws<OfficeLimitExceededException>(() => Load(new BrowserBookmarksLoadOptions { MaxInputBytes = 40 })).LimitName);
    }

    [Theory]
    [InlineData("")]
    [InlineData("plain text")]
    [InlineData("{")]
    [InlineData("{\"roots\":")]
    [InlineData("{\"roots\":[]}")]
    [InlineData("{\"roots\":{}}")]
    [InlineData("{\"roots\":{\"bookmark_bar\":[]}}")]
    [InlineData("{\"roots\":{\"bookmark_bar\":{\"type\":\"folder\"}}}")]
    [InlineData("{\"guid\":\"other\"}")]
    [InlineData("{\"guid\":\"root________\",\"children\":[]}")]
    [InlineData("<plist version=\"1.0\"><dict><key>WebBookmarkType</key><string>WebBookmarkTypeList</string></dict></plist>")]
    [InlineData("<plist version=\"1.0\"><dict><key>Children</key></dict></plist>")]
    [InlineData("<plist version=\"1.0\"><array/></plist>")]
    [InlineData("mozLz40\0")]
    public void FilesThatAreNotBookmarksAreNamedAsDamaged(string content) => Assert.Throws<OfficeInvalidFileException>(() => BrowserTestFiles.Parse(content));

    [Fact]
    public void AFileKeepsItsFormatWhenItIsSavedAgain() {
        using var folder = new TemporaryFolder();
        string native = folder.At("Bookmarks"), html = folder.At("list.html");
        File.Copy(BrowserTestFiles.Fixture("chrome-159.json"), native);
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(native);
        bookmarks.Toolbar.AddBookmark("New", "https://example.net/");
        bookmarks.Save();
        Assert.Equal(BrowserBookmarkFormat.ChromiumJson, BrowserBookmarks.Load(native).SourceFormat);

        bookmarks.Save(html);
        bookmarks.Save();
        Assert.Equal(BrowserBookmarkFormat.NetscapeHtml, BrowserBookmarks.Load(html).SourceFormat);
        Assert.Throws<NotSupportedException>(() => bookmarks.Save(folder.At("list.csv"), new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.Opml }));
        Assert.Throws<NotSupportedException>(() => bookmarks.Save(folder.At("Bookmarks.plist")));
        bookmarks.Save(folder.At("copy.json"));
        Assert.Equal(BrowserBookmarkFormat.ChromiumJson, BrowserBookmarks.Load(folder.At("copy.json")).SourceFormat);
    }
}
