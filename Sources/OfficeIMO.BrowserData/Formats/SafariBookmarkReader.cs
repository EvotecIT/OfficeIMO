namespace OfficeIMO.BrowserData;

/// <summary>Reads Safari's <c>Bookmarks.plist</c>. Its sync dictionaries hold account tokens and are skipped unread.</summary>
internal static class SafariBookmarkReader {
    internal const string SyncKey = "Sync";

    internal static void Read(byte[] bytes, BookmarkBuilder building) {
        // An item is a handful of dictionaries with a dozen values, and a folder level takes a list and a dictionary.
        var reader = new PropertyListReader(SyncKey, building.MaxValues, building.MaxDepth * 2 + 8, building.CancellationToken);
        if (reader.Read(bytes) is not Dictionary<string, object?> root || Text(root, "WebBookmarkType") != "WebBookmarkTypeList"
            || !root.TryGetValue("Children", out object? top) || top is not List<object?>)
            throw new InvalidDataException("The property list isn't a Safari bookmarks file.");
        BrowserBookmarks bookmarks = building.Bookmarks;
        bookmarks.HasSyncData = reader.HasSkippedValues;
        foreach (Dictionary<string, object?> child in Children(root)) {
            BrowserBookmarkFolder? folder = Text(child, "Title") switch {
                "BookmarksBar" => bookmarks.Toolbar,
                "BookmarksMenu" => bookmarks.Menu,
                "com.apple.ReadingList" => bookmarks.ReadingList,
                _ => null
            };
            if (folder != null && Text(child, "WebBookmarkType") == "WebBookmarkTypeList") ReadChildren(child, folder, building, 1);
            else ReadItem(child, bookmarks.Other, building, 1);
        }
    }

    private static void ReadChildren(Dictionary<string, object?> source, BrowserBookmarkFolder folder, BookmarkBuilder building, int depth) {
        foreach (Dictionary<string, object?> child in Children(source)) ReadItem(child, folder, building, depth);
    }

    private static void ReadItem(Dictionary<string, object?> source, BrowserBookmarkFolder folder, BookmarkBuilder building, int depth) {
        switch (Text(source, "WebBookmarkType")) {
            case "WebBookmarkTypeList":
                building.Count(depth);
                ReadChildren(source, folder.AddFolder(Text(source, "Title") ?? string.Empty), building, depth + 1);
                break;
            case "WebBookmarkTypeLeaf" when Text(source, "URLString") is { } url:
                building.Count(depth);
                BrowserBookmark bookmark = folder.AddBookmark(Dictionary(source, "URIDictionary") is { } names && Text(names, "title") is { } title ? title : url, url);
                if (Dictionary(source, "ReadingList") is not { } details) break;
                bookmark.Added = details.TryGetValue("DateAdded", out object? added) ? added as DateTimeOffset? : null;
                bookmark.Description = Text(details, "PreviewText");
                break;
            // Safari's own entries, such as History.
            case "WebBookmarkTypeProxy":
                break;
            default:
                building.Findings.Add("Entries of an unknown type aren't read", OfficeConversionLossKind.Omission, folder);
                break;
        }
    }

    private static IEnumerable<Dictionary<string, object?>> Children(Dictionary<string, object?> source) =>
        source.TryGetValue("Children", out object? children) && children is List<object?> items ? items.OfType<Dictionary<string, object?>>() : Array.Empty<Dictionary<string, object?>>();

    private static Dictionary<string, object?>? Dictionary(Dictionary<string, object?> source, string name) =>
        source.TryGetValue(name, out object? value) ? value as Dictionary<string, object?> : null;

    private static string? Text(Dictionary<string, object?> source, string name) => source.TryGetValue(name, out object? value) ? value as string : null;
}
