namespace OfficeIMO.BrowserData.Tests;

/// <summary>Invented browser data. Nothing here looks at a browser installed on the machine.</summary>
internal static class BrowserTestFiles {
    internal static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", name);

    internal static BrowserBookmarks Parse(string text, BrowserBookmarksLoadOptions? options = null) =>
        BrowserBookmarks.Load(new MemoryStream(Encoding.UTF8.GetBytes(text)), options);

    internal static string Text(BrowserBookmarks bookmarks, BrowserBookmarkFormat format) => Encoding.UTF8.GetString(bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = format }));

    internal static BrowserBookmarks Reopen(BrowserBookmarks bookmarks, BrowserBookmarkFormat format) =>
        BrowserBookmarks.Load(new MemoryStream(bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = format })), new BrowserBookmarksLoadOptions { Format = format });

    /// <summary>One line per item: the folders above it, its kind, and every value the model holds.</summary>
    internal static string[] Describe(BrowserBookmarks bookmarks) {
        var lines = new List<string>();
        string[] roots = { "toolbar", "menu", "other", "mobile", "reading" };
        for (int root = 0; root < roots.Length; root++) Add(bookmarks.Roots[root], roots[root]);
        return lines.ToArray();

        void Add(BrowserBookmarkFolder folder, string path) {
            foreach (BrowserBookmarkNode node in folder.Children) {
                string dates = node.Added?.ToString("O") + "|" + node.Modified?.ToString("O");
                if (node is BrowserBookmark bookmark)
                    lines.Add($"{path}/{node.Title} -> {bookmark.Url}|{dates}|{string.Join(",", bookmark.Tags)}|{bookmark.Keyword}|{bookmark.Description}");
                else lines.Add($"{path}/{(node is BrowserBookmarkSeparator ? "---" : node.Title + "/")}|{dates}");
                if (node is BrowserBookmarkFolder nested) Add(nested, path + "/" + nested.Title);
            }
        }
    }

    internal static OfficeConversionReport Report(BrowserBookmarks bookmarks, BrowserBookmarkFormat format) =>
        bookmarks.Save(new MemoryStream(), new BrowserBookmarksSaveOptions { Format = format });

    internal static BrowserBookmarks Sample() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        DateTimeOffset added = new(2026, 2, 3, 4, 5, 6, TimeSpan.Zero);
        BrowserBookmark first = bookmarks.Toolbar.AddBookmark("Example & <b>site</b>", "https://example.com/a?b=1&c=\"2\"");
        (first.Added, first.Modified, first.Keyword, first.Description) = (added, added.AddDays(1), "ex", "Two\nlines & <tags>");
        first.Tags.Add("news");
        first.Tags.Add("work");
        BrowserBookmarkFolder folder = bookmarks.Toolbar.AddFolder("Zażółć 😀/\\");
        folder.Added = added;
        folder.AddBookmark("Script", "javascript:alert('x')");
        folder.AddSeparator();
        folder.AddFolder("Empty");
        bookmarks.Menu.AddBookmark("Menu item", "https://example.com/menu");
        bookmarks.Other.AddBookmark("Other item", "https://example.com/other");
        bookmarks.Mobile.AddBookmark("Phone", "https://m.example.com/");
        bookmarks.ReadingList.AddBookmark("Later", "https://example.com/later").Description = "Preview";
        return bookmarks;
    }
}

/// <summary>A folder that is deleted at the end of the test.</summary>
internal sealed class TemporaryFolder : IDisposable {
    internal TemporaryFolder() {
        Root = Path.Combine(Path.GetTempPath(), "officeimo-browser-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Root);
    }

    internal string Root { get; }

    internal string At(string path) => Path.Combine(Root, path.Replace('/', Path.DirectorySeparatorChar));

    internal string Write(string path, string text) => Write(path, Encoding.UTF8.GetBytes(text));

    internal string Write(string path, byte[] content) {
        string full = At(path);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        File.WriteAllBytes(full, content);
        return full;
    }

    public void Dispose() => Directory.Delete(Root, recursive: true);
}
