using static OfficeIMO.Browser.JsonBookmarkFields;

namespace OfficeIMO.Browser;

/// <summary>The fixed values of a Firefox bookmark backup.</summary>
internal static class FirefoxFormat {
    internal const string Bookmark = "text/x-moz-place", Folder = "text/x-moz-place-container", Separator = "text/x-moz-place-separator";
    internal const string DescriptionNote = "bookmarkProperties/description";

    // Firefox ignores both. They let a file written here come back complete.
    internal const string Role = "officeimoRole", ReadingListRole = "readingList", Description = "officeimoDescription";

    internal const string TagsRoot = "tagsFolder", TagsGuid = "tags________";

    internal sealed class Root {
        internal Root(string guid, string name, string title, Func<BrowserBookmarks, BrowserBookmarkFolder> folder) =>
            (Guid, Name, Title, Folder) = (guid, name, title, folder);

        internal string Guid { get; }
        internal string Name { get; }
        internal string Title { get; }
        internal Func<BrowserBookmarks, BrowserBookmarkFolder> Folder { get; }
    }

    internal static readonly Root[] Roots = {
        new("menu________", "bookmarksMenuFolder", "menu", static bookmarks => bookmarks.Menu),
        new("toolbar_____", "toolbarFolder", "toolbar", static bookmarks => bookmarks.Toolbar),
        new("unfiled_____", "unfiledBookmarksFolder", "unfiled", static bookmarks => bookmarks.Other),
        new("mobile______", "mobileFolder", "mobile", static bookmarks => bookmarks.Mobile)
    };
}

internal static class FirefoxBookmarkReader {
    private static readonly HashSet<string> Modelled = new(StringComparer.Ordinal) {
        "children", "dateAdded", "lastModified", "title", "type", "typeCode", "uri", "tags", "keyword", FirefoxFormat.Role, FirefoxFormat.Description
    };

    internal static void Read(string json, BookmarkBuilder building) {
        JsonData places = JsonMembers.Parse(json);
        if (places.Text("guid") != "root________" && places.Text("root") != "placesRoot")
            throw new InvalidDataException("The JSON isn't a bookmark file of a supported browser.");
        var tags = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        foreach (JsonData child in places.Children()) {
            string? guid = child.Text("guid"), name = child.Text("root");
            FirefoxFormat.Root? root = FirefoxFormat.Roots.FirstOrDefault(candidate => candidate.Guid == guid || candidate.Name == name);
            if (root != null) {
                BrowserBookmarkFolder folder = root.Folder(building.Bookmarks);
                ReadFields(child, folder, building);
                ReadChildren(child, folder, building, 1);
            } else if (guid == FirefoxFormat.TagsGuid || name == FirefoxFormat.TagsRoot) ReadTags(child, tags, building);
            else building.Findings.Add("Entries outside the known top folders aren't read", OfficeConversionLossKind.Omission);
        }
        if (tags.Count == 0) return;
        foreach (BrowserBookmark bookmark in building.Bookmarks.GetBookmarks()) {
            if (!tags.TryGetValue(bookmark.Url, out List<string>? named)) continue;
            var own = new HashSet<string>(bookmark.Tags, StringComparer.Ordinal);
            foreach (string tag in named) {
                // Many bookmarks with one address each get its tags, so these count like items.
                building.Count();
                if (own.Add(tag)) bookmark.Tags.Add(tag);
            }
        }
    }

    // Backups of older versions keep tags as folders of addresses.
    private static void ReadTags(JsonData root, Dictionary<string, List<string>> tags, BookmarkBuilder building) {
        foreach (JsonData tag in root.Children()) {
            if (tag.Text("title") is not { Length: > 0 } title) continue;
            foreach (JsonData entry in tag.Children()) {
                building.Count();
                if (entry.Text("uri") is not { } uri) continue;
                if (!tags.TryGetValue(uri, out List<string>? named)) tags[uri] = named = new List<string>();
                named.Add(BookmarkText.Valid(title));
            }
        }
    }

    private static void ReadChildren(JsonData source, BrowserBookmarkFolder folder, BookmarkBuilder building, int depth) {
        foreach (JsonData child in source.Children()) {
            building.Count(depth);
            string title = child.Text("title") ?? string.Empty;
            string? type = child.Text("type") ?? (child.Kind == JsonDataKind.Object ? child.Whole("typeCode") : null) switch {
                1 => FirefoxFormat.Bookmark,
                2 => FirefoxFormat.Folder,
                3 => FirefoxFormat.Separator,
                _ => null
            };
            switch (type) {
                case FirefoxFormat.Bookmark when child.Text("uri") is { } url:
                    BrowserBookmark bookmark = folder.AddBookmark(title, url);
                    ReadFields(child, bookmark, building);
                    foreach (string tag in (child.Text("tags") ?? string.Empty).Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                        bookmark.Tags.Add(BookmarkText.Valid(tag.Trim()));
                    bookmark.Keyword = child.Text("keyword");
                    bookmark.Description = child.Text(FirefoxFormat.Description) ?? Note(child);
                    break;
                case FirefoxFormat.Folder when folder.Parent == null && child.Text(FirefoxFormat.Role) == FirefoxFormat.ReadingListRole:
                    BrowserBookmarkFolder readingList = building.Bookmarks.ReadingList;
                    if (title.Length > 0) readingList.Title = title;
                    ReadFields(child, readingList, building);
                    ReadChildren(child, readingList, building, depth);
                    break;
                case FirefoxFormat.Folder:
                    BrowserBookmarkFolder nested = folder.AddFolder(title);
                    ReadFields(child, nested, building);
                    ReadChildren(child, nested, building, depth + 1);
                    break;
                case FirefoxFormat.Separator:
                    ReadFields(child, folder.AddSeparator(), building);
                    break;
                default:
                    building.Findings.Add("Entries of an unknown type aren't read", OfficeConversionLossKind.Omission, folder);
                    break;
            }
        }
    }

    internal static string? Note(JsonData node) =>
        node.TryGetProperty("annos", out JsonData notes) && notes.Kind == JsonDataKind.Array
            ? notes.Items.FirstOrDefault(note => note.Text("name") == FirefoxFormat.DescriptionNote)?.Text("value") : null;

    private static void ReadFields(JsonData source, BrowserBookmarkNode node, BookmarkBuilder building) {
        node.Added = Date(source, "dateAdded", node, building);
        node.Modified = Date(source, "lastModified", node, building);
        node.Native = NativeFields.From(NativeFormat.Firefox, source.Properties.Where(property => !Modelled.Contains(property.Key)));
    }

    private static DateTimeOffset? Date(JsonData source, string name, BrowserBookmarkNode node, BookmarkBuilder building) {
        if (!source.TryGetProperty(name, out _)) return null;
        long? value = source.Whole(name);
        DateTimeOffset? date = value is { } microseconds ? BookmarkText.FromUnixMicroseconds(microseconds) : null;
        if (date == null && value != 0) building.Findings.Add("Dates that can't be read are left empty", OfficeConversionLossKind.Omission, node);
        return date;
    }
}

internal sealed class FirefoxBookmarkWriter {
    private const string Name = "Firefox backups";
    private readonly BookmarkFindings _findings;
    private readonly CancellationToken _cancellationToken;
    private readonly HashSet<string> _guids = new(FirefoxFormat.Roots.Select(root => root.Guid), StringComparer.Ordinal) { "root________", FirefoxFormat.TagsGuid };
    private long _id = 1;

    private FirefoxBookmarkWriter(BookmarkFindings findings, CancellationToken cancellationToken) =>
        (_findings, _cancellationToken) = (findings, cancellationToken);

    internal static byte[] Write(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken) =>
        new FirefoxBookmarkWriter(findings, cancellationToken).Write(bookmarks);

    private byte[] Write(BrowserBookmarks bookmarks) {
        var children = new List<JsonData>();
        foreach (FirefoxFormat.Root root in FirefoxFormat.Roots) {
            BrowserBookmarkFolder folder = root.Folder(bookmarks);
            JsonData? readingList = null;
            if (folder == bookmarks.Other && bookmarks.ReadingList.Children.Count > 0) {
                _findings.Add("Firefox has no reading list, so it shows one as a folder in Other Bookmarks", OfficeConversionLossKind.Approximation, bookmarks.ReadingList);
                readingList = Node(bookmarks.ReadingList, folder.Children.Count, null, FirefoxFormat.ReadingListRole);
            }
            children.Add(Node(folder, children.Count, root, null, readingList));
        }
        return Bytes(JsonData.CreateObject(new[] {
            Field("guid", "root________"), Field("title", string.Empty), Field("index", 0), Field("id", 1), Field("typeCode", 2),
            Field("type", FirefoxFormat.Folder), Field("root", "placesRoot"), Field("children", JsonData.CreateArray(children))
        }));
    }

    private JsonData Node(BrowserBookmarkNode node, int index, FirefoxFormat.Root? root = null, string? role = null, JsonData? last = null) {
        _cancellationToken.ThrowIfCancellationRequested();
        NativeFields? native = node.Native is { Format: NativeFormat.Firefox } own ? own : null;
        var fields = new List<KeyValuePair<string, JsonData>>();
        string? guid = root?.Guid ?? (native?.Find("guid") is { Kind: JsonDataKind.String } stored && IsGuid(stored.GetString()) && _guids.Add(stored.GetString())
            ? stored.GetString() : null);
        // Firefox makes up a missing guid itself.
        if (guid != null) fields.Add(Field("guid", guid));
        fields.Add(Field("title", root?.Title ?? node.Title));
        fields.Add(Field("index", index));
        if (node.Added is { } added) fields.Add(Field("dateAdded", Math.Max(0, BookmarkText.ToUnixMicroseconds(added))));
        if (node.Modified is { } modified) fields.Add(Field("lastModified", Math.Max(0, BookmarkText.ToUnixMicroseconds(modified))));
        fields.Add(Field("id", ++_id));
        switch (node) {
            case BrowserBookmark bookmark:
                fields.Add(Field("typeCode", 1));
                fields.Add(Field("type", FirefoxFormat.Bookmark));
                AddBookmark(bookmark, native, fields);
                break;
            case BrowserBookmarkSeparator:
                fields.Add(Field("typeCode", 3));
                fields.Add(Field("type", FirefoxFormat.Separator));
                break;
            case BrowserBookmarkFolder folder:
                fields.Add(Field("typeCode", 2));
                fields.Add(Field("type", FirefoxFormat.Folder));
                if (root != null) fields.Add(Field("root", root.Name));
                if (role != null) fields.Add(Field(FirefoxFormat.Role, role));
                List<JsonData> children = folder.Children.Select((child, position) => Node(child, position)).ToList();
                if (last != null) children.Add(last);
                if (children.Count > 0) fields.Add(Field("children", JsonData.CreateArray(children)));
                break;
        }
        if (native != null) fields.AddRange(native.Values.Where(value => value.Key is not ("guid" or "index" or "id" or "root")));
        else _findings.AddNativeLoss(node, Name);
        return JsonData.CreateObject(fields);
    }

    private void AddBookmark(BrowserBookmark bookmark, NativeFields? native, List<KeyValuePair<string, JsonData>> fields) {
        fields.Add(Field("uri", bookmark.Url));
        if (BookmarkText.Scheme(bookmark.Url) == null) _findings.Add("Firefox skips a bookmark whose address has no scheme", OfficeConversionLossKind.Omission, bookmark);
        if (bookmark.Tags.Count > 0) {
            if (bookmark.Tags.Any(static tag => tag.IndexOf(',') >= 0))
                _findings.Add("Firefox separates tags with commas, so a tag with a comma becomes several", OfficeConversionLossKind.Approximation, bookmark);
            fields.Add(Field("tags", BookmarkText.Valid(string.Join(",", bookmark.Tags))));
        }
        if (!string.IsNullOrEmpty(bookmark.Keyword)) fields.Add(Field("keyword", BookmarkText.Valid(bookmark.Keyword!)));
        if (string.IsNullOrEmpty(bookmark.Description)) return;
        // Descriptions Firefox stored itself travel in its own field.
        if (native?.Find("annos") is { } notes && FirefoxBookmarkReader.Note(JsonData.CreateObject(new[] { Field("annos", notes) })) == bookmark.Description) return;
        fields.Add(Field(FirefoxFormat.Description, BookmarkText.Valid(bookmark.Description!)));
        _findings.Add("Firefox shows no bookmark descriptions; the file keeps them", OfficeConversionLossKind.Omission, bookmark);
    }

    private static bool IsGuid(string text) => text.Length == 12 && text.All(static character =>
        character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '-' or '_');
}
