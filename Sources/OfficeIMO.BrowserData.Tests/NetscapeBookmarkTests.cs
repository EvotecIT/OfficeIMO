namespace OfficeIMO.BrowserData.Tests;

public sealed class NetscapeBookmarkTests {
    private const string Header = "<!DOCTYPE NETSCAPE-Bookmark-file-1>\n<META HTTP-EQUIV=\"Content-Type\" CONTENT=\"text/html; charset=UTF-8\">\n<TITLE>Bookmarks</TITLE>\n";

    [Fact]
    public void AChromiumExportIsRead() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(Header + """
            <H1>Bookmarks</H1>
            <DL><p>
                <DT><H3 ADD_DATE="1772000000" LAST_MODIFIED="1772000100" PERSONAL_TOOLBAR_FOLDER="true">Lesezeichenleiste</H3>
                <DL><p>
                    <DT><A HREF="https://example.com/?a=1&amp;b=2" ADD_DATE="1772000000" ICON="data:image/png;base64,AAAA">Fish &amp; chips &lt;3</A>
                    <DT><H3 ADD_DATE="1772000000">Nested</H3>
                    <DL><p>
                        <DT><A HREF="javascript:void(0)">Script</A>
                    </DL><p>
                    <DT><A HREF="https://example.com/after">After</A>
                </DL><p>
                <DT><A HREF="https://example.org/">Outside</A>
            </DL><p>
            """);

        Assert.Equal("Lesezeichenleiste", bookmarks.Toolbar.Title);
        Assert.Equal(new[] {
            "toolbar/Fish & chips <3 -> https://example.com/?a=1&b=2|2026-02-25T06:13:20.0000000+00:00||||", "toolbar/Nested/|2026-02-25T06:13:20.0000000+00:00|",
            "toolbar/Nested/Script -> javascript:void(0)|||||", "toolbar/After -> https://example.com/after|||||", "other/Outside -> https://example.org/|||||"
        }, BrowserTestFiles.Describe(bookmarks));
        Assert.Contains("ICON=\"data:image/png;base64,AAAA\"", BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.NetscapeHtml));
    }

    [Fact]
    public void AFirefoxExportIsRead() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(Header + """
            <H1>Lesezeichen-Menü</H1>
            <DL><p>
                <DT><A HREF="https://example.com/" ADD_DATE="1772000000" LAST_MODIFIED="1772000100" SHORTCUTURL="ex" TAGS="news,work">Tagged</A>
                <DD>First line
            second line
                <HR>    <DT><H3 PERSONAL_TOOLBAR_FOLDER="true">Symbolleiste</H3>
                <DL><p>
                    <DT><A HREF="https://example.com/bar">Bar</A>
                </DL><p>
                <DT><H3 UNFILED_BOOKMARKS_FOLDER="true">Weitere</H3>
                <DL><p>
                    <DT><A HREF="https://example.com/other">Other</A>
                </DL><p>
            </DL>
            """);

        Assert.Equal(new[] {
            "toolbar/Bar -> https://example.com/bar|||||",
            "menu/Tagged -> https://example.com/|2026-02-25T06:13:20.0000000+00:00|2026-02-25T06:15:00.0000000+00:00|news,work|ex|First line\nsecond line", "menu/---||",
            "other/Other -> https://example.com/other|||||"
        }, BrowserTestFiles.Describe(bookmarks).Select(line => line.Replace("\r", "")));
    }

    [Fact]
    public void ASafariExportIsRead() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(Header + """
            <H1>Bookmarks</H1>
            <DT><H3 FOLDED>Favorites</H3>
            <DL><p>
            <DT><A HREF="https://example.com/">Fav</A>
            </DL><p>
            <DT><H3 FOLDED id="com.apple.ReadingList">Reading List</H3>
            <DL><p>
            <DT><A HREF="https://example.com/later">Later</A>
            </DL><p>
            """);
        Assert.Equal(new[] { "toolbar/Fav -> https://example.com/|||||", "reading/Later -> https://example.com/later|||||" }, BrowserTestFiles.Describe(bookmarks));
    }

    [Theory]
    [InlineData("<H1>Bookmarks", "<DT><H3>Folder</H3>", "One</A>")]
    [InlineData("<H1>Bookmarks</H1>", "<DT><H3>Folder", "One</A>")]
    [InlineData("<H1>Bookmarks</H1>", "<DT><H3>Folder</H3>", "One")]
    public void AMissingEndTagLosesNoBookmark(string heading, string folder, string first) {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse($"<!DOCTYPE NETSCAPE-Bookmark-file-1>{heading}<DL>{folder}<DL><DT><A HREF=\"https://example.com/1\">{first}<DT><A HREF=\"https://example.com/2\">Two</A></DL></DL>");
        Assert.Equal(new[] { "Folder/One https://example.com/1", "Folder/Two https://example.com/2" }, bookmarks.GetBookmarks().Select(bookmark => $"{bookmark.Parent!.Title}/{bookmark.Title} {bookmark.Url}"));
    }

    [Theory]
    [InlineData("One<!-- <DT -->Two", "OneTwo")]
    [InlineData("One<!-- </A> --><b>Two</b>", "OneTwo")]
    [InlineData("One<!-->Two", "OneTwo")]
    [InlineData("One <!-- Two", "One ")]
    public void ACommentInATitleHidesNothingElse(string title, string expected) {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse($"<!DOCTYPE NETSCAPE-Bookmark-file-1><DL><DT><A HREF=\"https://example.com/1\">{title}</A><DT><A HREF=\"https://example.com/2\">Next</A></DL>");
        Assert.Equal(new[] { expected, "Next" }, bookmarks.GetBookmarks().Select(bookmark => bookmark.Title));
    }

    [Fact]
    public void AnEncodingThatRefusesErrorsReadsAFileOfAnyLength() {
        var strict = new UTF8Encoding(false, throwOnInvalidBytes: true);
        const string start = "<!DOCTYPE NETSCAPE-Bookmark-file-1><DL>";
        // The format is recognized by the first 8192 bytes, and one of these letters lies across their end.
        for (int shift = 0; shift < 2; shift++) {
            string html = start + new string(' ', shift) + "<DT><A HREF=\"https://example.com/\">" + new string('ż', 6000) + "</A></DL>";
            Assert.Equal(6000, Assert.Single(BrowserTestFiles.Parse(html, new BrowserBookmarksLoadOptions { Encoding = strict }).GetBookmarks()).Title.Length);
        }
    }

    [Fact]
    public void WhatABookmarkSaysDoesNotNameTheBrowser() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        bookmarks.Other.AddBookmark("Content-Security-Policy and UNFILED_BOOKMARKS_FOLDER", "https://example.com/?<H1>Bookmarks Menu</H1>");
        Assert.Equal(BrowserTestFiles.Describe(bookmarks), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.NetscapeHtml)));
        // Unescaped, as some tools write it.
        BrowserBookmarks loose = BrowserTestFiles.Parse("<!DOCTYPE NETSCAPE-Bookmark-file-1><H1>Bookmarks</H1><DL><p><DT><A HREF=\"https://example.com/\">A</A><DD><META HTTP-EQUIV=\"Content-Security-Policy\"><H1>Bookmarks Menu</H1></DL>");
        Assert.Single(loose.Other.Children);
    }

    [Fact]
    public void HtmlHoldsTheWholeModel() {
        BrowserBookmarks sample = BrowserTestFiles.Sample();
        Assert.Equal(BrowserTestFiles.Describe(sample), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(sample, BrowserBookmarkFormat.NetscapeHtml)));
        sample.Menu.Remove(sample.Menu.Children[0]);
        Assert.Equal(BrowserTestFiles.Describe(sample), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(sample, BrowserBookmarkFormat.NetscapeHtml)));
    }

    [Fact]
    public void NothingInTheFileCanLeaveItsPlaceInThePage() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(Header + "<DL><p><DT><A HREF=\"https://example.com/\" ONCLICK=\"alert(1)\" style='x' DATA-NOTE='\"><script>'>Title</A></DL>");
        bookmarks.Other.AddBookmark("</A><script>alert(1)</script>", "javascript:alert(\"1\")//\"><img src=x>");
        bookmarks.Other.AddFolder("</H3><script>");

        string html = BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.NetscapeHtml);

        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<img", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("ONCLICK", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("style", html, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(BrowserTestFiles.Describe(bookmarks), BrowserTestFiles.Describe(BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.NetscapeHtml)));
    }

    [Theory]
    [InlineData("iso-8859-2", 0xBF, "ż")]
    [InlineData("no-such-charset", 0xE9, "é")]
    [InlineData("us-ascii", 0xE9, "é")]
    public void OldExportsUseTheirCodePage(string charset, int letter, string expected) {
        byte[] html = Encoding.ASCII.GetBytes($"<META CONTENT=\"text/html; charset={charset}\"><DL><DT><A HREF=\"http://example.com/\">?</A></DL>");
        html[Array.IndexOf(html, (byte)'?')] = (byte)letter;
        Assert.Equal(expected, BrowserBookmarks.Load(new MemoryStream(html)).GetBookmarks()[0].Title);
    }

    [Theory]
    [InlineData("windows-1252", "Â©", true)]
    [InlineData("windows-1252", "plain", false)]
    [InlineData("utf-8", "Â©", false)]
    [InlineData("us-ascii", "Â©", false)]
    [InlineData("no-such-charset", "Â©", false)]
    public void AnEncodingTheContentSpeaksAgainstIsReported(string charset, string title, bool isReported) {
        string html = $"<META CONTENT=\"text/html; charset={charset}\"><DL><DT><A HREF=\"http://example.com/?charset=windows-1250\">{title}</A></DL>";
        // Both are valid readings of the same bytes.
        byte[] bytes = Encoding.GetEncoding(28591).GetBytes(html);

        BrowserBookmarks bookmarks = BrowserBookmarks.Load(new MemoryStream(bytes));
        Assert.Equal(title == "plain" ? title : "©", bookmarks.GetBookmarks()[0].Title);
        Assert.Equal(isReported, bookmarks.LoadDiagnostics.Any(diagnostic => diagnostic.Message.Contains("windows-1252")));

        BrowserBookmarks forced = BrowserBookmarks.Load(new MemoryStream(bytes), new BrowserBookmarksLoadOptions { Encoding = Encoding.GetEncoding(28591) });
        Assert.Equal(title, forced.GetBookmarks()[0].Title);
        Assert.Empty(forced.LoadDiagnostics);

        var wide = new BrowserBookmarksLoadOptions { Encoding = Encoding.Unicode };
        Assert.Equal(title, BrowserBookmarks.Load(new MemoryStream(Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(html)).ToArray()), wide).GetBookmarks()[0].Title);
    }

    [Theory]
    [InlineData("1772000000123")]
    [InlineData("1772000000123456")]
    public void DatesInSmallerUnitsAreRecognized(string date) {
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse($"<DL><DT><A HREF=\"http://example.com/\" ADD_DATE=\"{date}\">A</A></DL>");
        Assert.Equal(new DateTime(2026, 2, 25, 6, 13, 20), bookmarks.GetBookmarks()[0].Added!.Value.UtcDateTime, TimeSpan.FromSeconds(1));
    }
}
