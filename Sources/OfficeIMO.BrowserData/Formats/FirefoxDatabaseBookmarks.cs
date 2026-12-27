namespace OfficeIMO.BrowserData;

/// <summary>Reads the current bookmarks of Firefox from its <c>places.sqlite</c> database.</summary>
internal sealed class FirefoxDatabaseBookmarks {
    private const long Bookmark = 1, Folder = 2, Separator = 3;

    private readonly SqliteDatabase _database;
    private readonly BookmarkBuilder _building;
    private readonly SqliteTable _places;
    private readonly Dictionary<long, List<Item>> _children = new();
    private readonly Dictionary<long, List<string>> _tags = new();
    private readonly Dictionary<long, (string Keyword, string? PostData)> _keywordsByPlace = new(), _keywordsById = new();
    private readonly Dictionary<long, string> _descriptions = new();
    // Any number of bookmarks can show one page, so its address is read once.
    private readonly Dictionary<long, string?> _addresses = new();
    private int _shown;

    private sealed class Item {
        internal Item(SqliteRow row) => (Id, Type, Place, Position, Title, Keyword, Added, Modified, Guid) = (row.RowId, row.Integer("type") ?? 0, row.Integer("fk"),
            row.Integer("position") ?? 0, row.Text("title") ?? string.Empty, row.Integer("keyword_id"), row.Integer("dateAdded") ?? 0, row.Integer("lastModified") ?? 0, row.Text("guid"));

        internal long Id { get; }
        internal long Type { get; }
        internal long? Place { get; }
        internal long Position { get; }
        internal string Title { get; }
        internal long? Keyword { get; }
        internal long Added { get; }
        internal long Modified { get; }
        internal string? Guid { get; }
    }

    private FirefoxDatabaseBookmarks(SqliteDatabase database, BookmarkBuilder building) {
        (_database, _building) = (database, building);
        _places = Table("moz_places");
    }

    internal static BrowserBookmarks Read(SqliteDatabase database, BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        var building = new BookmarkBuilder(options, new BookmarkCount(), cancellationToken);
        new FirefoxDatabaseBookmarks(database, building).Read();
        BrowserBookmarks bookmarks = building.Complete();
        bookmarks.SourceFormat = BrowserBookmarkFormat.FirefoxJson;
        return bookmarks;
    }

    private SqliteTable Table(string name) => _database.Find(name) ?? throw new InvalidDataException($"The browser's database has no table '{name}'.");

    private IEnumerable<SqliteRow> Rows(string table) =>
        _database.Find(table) is { } found ? _database.Rows(found, _building.CancellationToken) : Array.Empty<SqliteRow>();

    private void Read() {
        var known = new Dictionary<string, Item>(StringComparer.Ordinal);
        int held = 0;
        foreach (SqliteRow row in _database.Rows(Table("moz_bookmarks"), _building.CancellationToken)) {
            var item = new Item(row);
            if (item.Guid is { } guid && (guid == FirefoxFormat.TagsGuid || FirefoxFormat.Roots.Any(root => root.Guid == guid))) {
                known[guid] = item;
                continue;
            }
            if (item.Guid == "root________") continue;
            _building.CheckPendingNodes(++held);
            long parent = row.Integer("parent") ?? 0;
            if (!_children.TryGetValue(parent, out List<Item>? siblings)) _children[parent] = siblings = new List<Item>();
            siblings.Add(item);
        }
        if (!FirefoxFormat.Roots.Any(root => known.ContainsKey(root.Guid))) throw new InvalidDataException("The browser's database has no bookmark folders.");
        // Rows come in the order of their ids, which breaks ties like Firefox does.
        foreach (long parent in _children.Keys.ToArray()) _children[parent] = _children[parent].OrderBy(static item => item.Position).ToList();
        ReadKeywords();
        ReadDescriptions();
        if (known.TryGetValue(FirefoxFormat.TagsGuid, out Item? tags)) ReadTags(tags);
        foreach (FirefoxFormat.Root root in FirefoxFormat.Roots) {
            if (!known.TryGetValue(root.Guid, out Item? item)) continue;
            BrowserBookmarkFolder folder = root.Folder(_building.Bookmarks);
            SetFields(item, folder);
            AddChildren(item.Id, folder, 1);
        }
        if (_shown < held) _building.Findings.Add("Entries outside the known top folders aren't read", OfficeConversionLossKind.Omission, count: held - _shown);
    }

    private void ReadKeywords() {
        foreach (SqliteRow row in Rows("moz_keywords")) {
            if (row.Text("keyword") is not { Length: > 0 } keyword) continue;
            var entry = (BookmarkText.Valid(keyword), row.Text("post_data"));
            // Old versions refer to the keyword from the bookmark instead.
            if (row.Integer("place_id") is { } place) _keywordsByPlace[place] = entry;
            else _keywordsById[row.RowId] = entry;
        }
    }

    // Firefox no longer has descriptions, but keeps those of old profiles in some versions.
    private void ReadDescriptions() {
        long name = Rows("moz_anno_attributes").FirstOrDefault(static row => row.Text("name") == FirefoxFormat.DescriptionNote)?.RowId ?? 0;
        if (name == 0) return;
        foreach (SqliteRow row in Rows("moz_items_annos"))
            if (row.Integer("anno_attribute_id") == name && row.Integer("item_id") is { } item && row.Text("content") is { Length: > 0 } text) _descriptions[item] = text;
    }

    // Each tag is a folder of the places that have it.
    private void ReadTags(Item root) {
        foreach (Item tag in Children(root.Id)) {
            _shown++;
            foreach (Item entry in Children(tag.Id)) {
                _shown++;
                _building.Count();
                if (tag.Title.Length == 0 || entry.Place is not { } place) continue;
                if (!_tags.TryGetValue(place, out List<string>? names)) _tags[place] = names = new List<string>();
                names.Add(BookmarkText.Valid(tag.Title));
            }
        }
    }

    // Taking the list out keeps folders that contain each other from repeating forever.
    private IReadOnlyList<Item> Children(long parent) {
        if (!_children.TryGetValue(parent, out List<Item>? items)) return Array.Empty<Item>();
        _children.Remove(parent);
        return items;
    }

    private void AddChildren(long parent, BrowserBookmarkFolder folder, int depth) {
        foreach (Item item in Children(parent)) {
            _shown++;
            _building.Count(depth);
            switch (item.Type) {
                case Bookmark when item.Place is { } place && Address(place) is { } url:
                    AddBookmark(item, place, url, folder);
                    break;
                case Folder:
                    BrowserBookmarkFolder nested = folder.AddFolder(item.Title);
                    SetFields(item, nested);
                    AddChildren(item.Id, nested, depth + 1);
                    break;
                case Separator:
                    SetFields(item, folder.AddSeparator());
                    break;
                default:
                    _building.Findings.Add(item.Type == Bookmark ? "Bookmarks without an address aren't read" : "Entries of an unknown type aren't read", OfficeConversionLossKind.Omission, folder);
                    break;
            }
        }
    }

    private string? Address(long place) {
        if (!_addresses.TryGetValue(place, out string? url)) {
            url = _database.Find(_places, place)?.Text("url") is { } address ? BookmarkText.Valid(address) : null;
            _addresses.Add(place, url);
        }
        return url;
    }

    private void AddBookmark(Item item, long place, string url, BrowserBookmarkFolder folder) {
        BrowserBookmark bookmark = folder.Add(BrowserBookmark.FromValidAddress(item.Title, url));
        string? postData = null;
        if (_keywordsByPlace.TryGetValue(place, out var keyword) || item.Keyword is { } id && _keywordsById.TryGetValue(id, out keyword)) (bookmark.Keyword, postData) = keyword;
        if (_descriptions.TryGetValue(item.Id, out string? description)) bookmark.Description = description;
        foreach (string tag in _tags.TryGetValue(place, out List<string>? tags) ? tags : new List<string>()) {
            _building.Count();
            bookmark.Tags.Add(tag);
        }
        SetFields(item, bookmark, postData);
    }

    private void SetFields(Item item, BrowserBookmarkNode node, string? postData = null) {
        node.Added = Date(item.Added, node);
        node.Modified = Date(item.Modified, node);
        var fields = new List<KeyValuePair<string, JsonData>>();
        if (item.Guid != null) fields.Add(JsonBookmarkFields.Field("guid", BookmarkText.Valid(item.Guid)));
        if (!string.IsNullOrEmpty(postData)) fields.Add(JsonBookmarkFields.Field("postData", BookmarkText.Valid(postData!)));
        node.Native = NativeFields.From(NativeFormat.Firefox, fields);
    }

    private DateTimeOffset? Date(long microseconds, BrowserBookmarkNode node) {
        DateTimeOffset? date = BookmarkText.FromUnixMicroseconds(microseconds);
        if (date == null && microseconds != 0) _building.Findings.Add("Dates that can't be read are left empty", OfficeConversionLossKind.Omission, node);
        return date;
    }
}
