using OfficeIMO.Json;

namespace OfficeIMO.BrowserData.Tests;

public sealed class ChromiumBookmarkTests {
    // Both files were written by the browser itself, from bookmarks added in a new empty profile.
    [Theory]
    [InlineData("chrome-159.json", "2026-12-25T08:22:48.3959300+00:00")]
    [InlineData("edge-159.json", "2026-12-25T08:26:41.2569370+00:00")]
    public void ABrowsersOwnFileComesBackWithEveryFieldAndItsChecksum(string name, string firstAdded) {
        string path = BrowserTestFiles.Fixture(name);
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(path);

        Assert.Equal(BrowserBookmarkFormat.ChromiumJson, bookmarks.SourceFormat);
        Assert.Equal(new[] { "https://example.com/a?b=1&c=2", "javascript:alert('x')", "data:text/html,<b>x</b>", "http://example.org/x#y" },
            bookmarks.GetBookmarks().Select(bookmark => bookmark.Url));
        Assert.Equal("Zażółć 😀", bookmarks.Toolbar.Children[1].Title);
        Assert.Equal("Empty", ((BrowserBookmarkFolder)bookmarks.Toolbar.Children[1]).Children[2].Title);
        Assert.Equal(firstAdded, bookmarks.Toolbar.Children[0].Added!.Value.ToString("O"));

        OfficeConversionReport? report = null;
        byte[] saved = bookmarks.ToBytes(new BrowserBookmarksSaveOptions { OnReport = value => report = value });
        Assert.True(JsonData.DeepEquals(JsonData.Parse(File.ReadAllText(path)), JsonData.Parse(Encoding.UTF8.GetString(saved))));
        Assert.Empty(report!.Diagnostics);
    }

    [Fact]
    public void ItemsWithTheSameIdOrGuidGetNewOnes() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(BrowserTestFiles.Fixture("edge-159.json"));
        bookmarks.Mobile.AddCopy(bookmarks.Toolbar.Children[1]);
        bookmarks.Mobile.AddBookmark("New", "https://example.net/");

        var ids = new List<string>();
        var guids = new List<string>();
        Collect(JsonData.Parse(BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.ChromiumJson)), ids, guids);

        // Four roots, seven items, the copied folder with its three items, and the new bookmark.
        Assert.Equal(15, ids.Count);
        Assert.Equal(15, ids.Distinct().Count());
        Assert.Equal(15, guids.Distinct().Count());
        Assert.All(ids, id => Assert.InRange(long.Parse(id), 1, 100));
    }

    private static void Collect(JsonData data, List<string> ids, List<string> guids) {
        if (data.Kind == JsonDataKind.Array) foreach (JsonData item in data.Items) Collect(item, ids, guids);
        if (data.Kind != JsonDataKind.Object) return;
        foreach (KeyValuePair<string, JsonData> property in data.Properties) {
            if (property.Key == "id") ids.Add(property.Value.GetString());
            else if (property.Key == "guid") guids.Add(property.Value.GetString());
            else Collect(property.Value, ids, guids);
        }
    }

    [Fact]
    public void SyncDataIsNeverRead() {
        string json = File.ReadAllText(BrowserTestFiles.Fixture("chrome-159.json"));
        // A value that isn't JSON fails any reader that looks at it, and the name can be written with an escape.
        json = json.Substring(0, json.LastIndexOf(',')) + ", \"sync\\u005fmetadata\": {\"token\": [secret-token]}, \"version\": 1 }";

        string saved = BrowserTestFiles.Text(BrowserTestFiles.Parse(json), BrowserBookmarkFormat.ChromiumJson);

        Assert.DoesNotContain("secret-token", saved);
        Assert.DoesNotContain("sync", saved.Replace("\"synced\"", ""));
        Assert.Contains("b44aa5f2c7e2402cdad3eae332dd1de1", saved);
    }

    [Fact]
    public void WhatChromiumCannotHoldIsReported() {
        BrowserBookmarks bookmarks = BrowserTestFiles.Sample();
        bookmarks.Other.AddBookmark("Search", "place:sort=1");
        bookmarks.Other.AddBookmark("No scheme", "example.com");

        OfficeConversionReport report = BrowserTestFiles.Report(bookmarks, BrowserBookmarkFormat.ChromiumJson);
        BrowserBookmarks saved = BrowserTestFiles.Reopen(bookmarks, BrowserBookmarkFormat.ChromiumJson);

        string messages = string.Join("\n", report.Diagnostics.Select(diagnostic => diagnostic.Message));
        foreach (string lost in new[] { "separators (1 item)", "tags (1 item)", "keywords (1 item)", "descriptions (2 items)", "change date", "Bookmarks Menu", "Reading List", "reject the address, so the bookmark is left out (2 items)" })
            Assert.Contains(lost, messages);
        Assert.Equal(new[] { "Other item", "Bookmarks Menu", "Reading List" }, saved.Other.Children.Select(child => child.Title));
        Assert.Throws<OfficeConversionException>(() => bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.ChromiumJson, LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void BookmarksInTheBrowsersOwnFoldersStayInItsFile() {
        string json = File.ReadAllText(BrowserTestFiles.Fixture("edge-159.json"));
        int workspaces = json.IndexOf("\"workspaces_v2\"", StringComparison.Ordinal);
        int children = json.IndexOf("[  ]", workspaces, StringComparison.Ordinal);
        json = json.Substring(0, children) + "[ { \"date_added\": \"0\", \"guid\": \"00000000-0000-4000-8000-000000000001\", \"id\": \"12\", \"name\": \"Kept\", \"type\": \"url\", \"url\": \"https://kept.example/\" } ]" + json.Substring(children + 4);
        OfficeConversionReport? read = null;
        BrowserBookmarks bookmarks = BrowserTestFiles.Parse(json, new BrowserBookmarksLoadOptions { OnReport = report => read = report });

        Assert.Contains("workspaces_v2", Assert.Single(read!.Diagnostics).Message);
        Assert.Contains("https://kept.example/", BrowserTestFiles.Text(bookmarks, BrowserBookmarkFormat.ChromiumJson));
        Assert.Contains(BrowserTestFiles.Report(bookmarks, BrowserBookmarkFormat.NetscapeHtml).Diagnostics, diagnostic => diagnostic.Message.Contains("workspaces_v2"));
    }

    [Fact]
    public void FoldersTooDeepForTheBrowserAreRefused() {
        BrowserBookmarks bookmarks = BrowserBookmarks.Create();
        BrowserBookmarkFolder folder = bookmarks.Toolbar;
        for (int depth = 0; depth < 95; depth++) folder = folder.AddFolder("Level");
        Assert.NotEmpty(bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.ChromiumJson }));
        folder.AddFolder("Too deep");
        Assert.Throws<NotSupportedException>(() => bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.ChromiumJson }));
    }
}
