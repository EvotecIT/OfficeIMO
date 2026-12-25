using System.Security.Cryptography;
using static OfficeIMO.Browser.JsonBookmarkFields;

namespace OfficeIMO.Browser;

/// <summary>Parts of a Chromium file outside the model.</summary>
internal sealed class ChromiumFileState {
    /// <summary>Members of <c>roots</c> besides the three every Chromium browser has, such as Edge's workspaces.</summary>
    internal IReadOnlyList<KeyValuePair<string, JsonData>> ExtraRoots { get; set; } = Array.Empty<KeyValuePair<string, JsonData>>();

    /// <summary>Whether the checksum covers the extra root folders too, as Edge's does.</summary>
    internal bool ChecksumCoversExtraRoots { get; set; }

    internal bool HasSha256 { get; set; }
}

/// <summary>The names and fixed values of Chromium's <c>Bookmarks</c> file.</summary>
internal static class ChromiumFormat {
    internal const string Toolbar = "bookmark_bar", Other = "other", Mobile = "synced", EdgeWorkspaces = "workspaces_v2";
    internal const string SyncData = "sync_metadata";

    // Chromium's JSON parser stops at 200 nested values, and a folder takes two.
    internal const int DeepestFolder = 95;

    internal static readonly string[] Roots = { Toolbar, Other, Mobile };

    internal static readonly Dictionary<string, KeyValuePair<long, string>> RootIds = new(StringComparer.Ordinal) {
        [Toolbar] = new(1, "0bc5d13f-2cba-5d74-951f-3f233fe6c908"),
        [Other] = new(2, "82b081ec-3dd3-529c-8475-ab6c344590dd"),
        [Mobile] = new(3, "4cf2e351-0e85-532b-bb37-df045d8f8d0f")
    };

    internal static bool IsFolder(JsonData node) => node.Text("type") == "folder";

    /// <summary>
    /// The text the browser hashes to notice edits made elsewhere: id, title and address of every item in order. A file with
    /// another checksum still loads, but every item gets a new id.
    /// </summary>
    internal static string Checksum(HashAlgorithm algorithm, IEnumerable<JsonData> roots) {
        using (algorithm) {
            foreach (JsonData root in roots) Add(algorithm, root);
            algorithm.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
            return Hex(algorithm.Hash!);
        }
    }

    internal static string Hex(byte[] bytes) {
        var text = new StringBuilder(bytes.Length * 2);
        foreach (byte value in bytes) text.Append(value.ToString("x2", CultureInfo.InvariantCulture));
        return text.ToString();
    }

    internal static HashAlgorithm Md5() {
#pragma warning disable CA5351 // The file format defines this checksum; it protects nothing.
        return MD5.Create();
#pragma warning restore CA5351
    }

    private static void Add(HashAlgorithm algorithm, JsonData node) {
        Add(algorithm, Encoding.UTF8, node.Text("id") ?? string.Empty);
        Add(algorithm, Encoding.Unicode, node.Text("name") ?? string.Empty);
        if (!IsFolder(node)) {
            Add(algorithm, Encoding.UTF8, "url");
            Add(algorithm, Encoding.UTF8, node.Text("url") ?? string.Empty);
            return;
        }
        Add(algorithm, Encoding.UTF8, "folder");
        foreach (JsonData child in node.Children()) Add(algorithm, child);
    }

    private static void Add(HashAlgorithm algorithm, Encoding encoding, string text) {
        byte[] bytes = encoding.GetBytes(text);
        algorithm.TransformBlock(bytes, 0, bytes.Length, null, 0);
    }
}

internal static class ChromiumBookmarkReader {
    private static readonly HashSet<string> Modelled = new(StringComparer.Ordinal) { "children", "date_added", "date_modified", "name", "type", "url" };

    internal static void Read(string json, BookmarkBuilder building) {
        JsonData? roots = null;
        string? checksum = null;
        var state = new ChromiumFileState();
        foreach (JsonMembers.Member member in JsonMembers.Read(json)) {
            switch (member.Name) {
                case "roots": roots = JsonMembers.Parse(member.Text); break;
                case "checksum": checksum = JsonMembers.Parse(member.Text) is { Kind: JsonDataKind.String } value ? value.GetString() : null; break;
                case "checksum_sha256": state.HasSha256 = true; break;
                case "version": break;
                case ChromiumFormat.SyncData: building.Bookmarks.HasSyncData = true; break;
                default:
                    building.Findings.Add($"The file's \"{member.Name}\" member isn't read", OfficeConversionLossKind.Omission);
                    break;
            }
        }
        if (roots is not { Kind: JsonDataKind.Object }) throw new InvalidDataException("The bookmarks file has no roots.");
        ReadRoot(roots, ChromiumFormat.Toolbar, building.Bookmarks.Toolbar, building);
        ReadRoot(roots, ChromiumFormat.Other, building.Bookmarks.Other, building);
        ReadRoot(roots, ChromiumFormat.Mobile, building.Bookmarks.Mobile, building);

        state.ExtraRoots = roots.Properties.Where(root => !ChromiumFormat.Roots.Contains(root.Key)).ToArray();
        foreach (KeyValuePair<string, JsonData> extra in state.ExtraRoots) {
            int bookmarks = CountBookmarks(extra.Value);
            if (bookmarks > 0) {
                building.Findings.Add($"Bookmarks in the browser's own \"{extra.Key}\" folder aren't listed, and only Chromium JSON keeps them",
                    OfficeConversionLossKind.Omission, count: bookmarks);
            }
        }
        JsonData[] three = ChromiumFormat.Roots.Select(name => roots.Object(name)).OfType<JsonData>().ToArray();
        JsonData[] extras = state.ExtraRoots.Select(root => root.Value).Where(ChromiumFormat.IsFolder).ToArray();
        state.ChecksumCoversExtraRoots = extras.Length > 0 && checksum != ChromiumFormat.Checksum(ChromiumFormat.Md5(), three)
            && (checksum == ChromiumFormat.Checksum(ChromiumFormat.Md5(), three.Concat(extras)) || roots.Object(ChromiumFormat.EdgeWorkspaces) != null);
        building.Bookmarks.Chromium = state;
    }

    internal static int CountBookmarks(JsonData node) => node.Kind switch {
        JsonDataKind.Object => (node.Text("type") == "url" ? 1 : 0) + node.Properties.Sum(property => CountBookmarks(property.Value)),
        JsonDataKind.Array => node.Items.Sum(CountBookmarks),
        _ => 0
    };

    private static void ReadRoot(JsonData roots, string name, BrowserBookmarkFolder folder, BookmarkBuilder building) {
        if (roots.Object(name) is not { } root) return;
        if (root.Text("name") is { Length: > 0 } title) folder.Title = title;
        ReadFields(root, folder, building);
        ReadChildren(root, folder, building, 1);
    }

    private static void ReadChildren(JsonData source, BrowserBookmarkFolder folder, BookmarkBuilder building, int depth) {
        foreach (JsonData child in source.Children()) {
            building.Count(depth);
            string title = child.Text("name") ?? string.Empty;
            BrowserBookmarkNode node;
            if (ChromiumFormat.IsFolder(child)) node = folder.AddFolder(title);
            else if (child.Text("type") == "url" && child.Text("url") is { } url) node = folder.AddBookmark(title, url);
            else {
                building.Findings.Add("Entries of an unknown type aren't read", OfficeConversionLossKind.Omission, folder);
                continue;
            }
            ReadFields(child, node, building);
            if (node is BrowserBookmarkFolder nested) ReadChildren(child, nested, building, depth + 1);
        }
    }

    private static void ReadFields(JsonData source, BrowserBookmarkNode node, BookmarkBuilder building) {
        node.Added = Date(source, "date_added", node, building);
        node.Modified = Date(source, "date_modified", node, building);
        node.Native = NativeFields.From(NativeFormat.Chromium, source.Properties.Where(property => !Modelled.Contains(property.Key)));
    }

    private static DateTimeOffset? Date(JsonData source, string name, BrowserBookmarkNode node, BookmarkBuilder building) {
        if (source.Kind != JsonDataKind.Object || !source.TryGetProperty(name, out _)) return null;
        long? value = source.Whole(name);
        DateTimeOffset? date = value is { } microseconds ? BookmarkText.FromWindowsMicroseconds(microseconds) : null;
        if (date == null && value != 0) building.Findings.Add("Dates that can't be read are left empty", OfficeConversionLossKind.Omission, node);
        return date;
    }
}

internal sealed class ChromiumBookmarkWriter {
    private const string Name = "Chromium browsers";
    private readonly BookmarkFindings _findings;
    private readonly CancellationToken _cancellationToken;
    private readonly HashSet<long> _ids = new() { 0, 1, 2, 3 };
    private readonly HashSet<string> _guids = new(ChromiumFormat.RootIds.Values.Select(root => root.Value), StringComparer.Ordinal);
    private long _nextId;

    private ChromiumBookmarkWriter(BookmarkFindings findings, CancellationToken cancellationToken) =>
        (_findings, _cancellationToken) = (findings, cancellationToken);

    internal static byte[] Write(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken) =>
        new ChromiumBookmarkWriter(findings, cancellationToken).Write(bookmarks);

    /// <summary>The bookmarks as a Chromium browser holds them, without what it can't, and with the top folders it doesn't have inside Other bookmarks.</summary>
    internal static BrowserBookmarks Adapt(BrowserBookmarks bookmarks, BookmarkFindings findings) {
        foreach (BrowserBookmarkFolder root in new[] { bookmarks.Menu, bookmarks.ReadingList }.Where(static root => root.Children.Count > 0))
            findings.Add($"{Name} have no \"{root.Title}\" of their own, so it becomes a folder in Other bookmarks", OfficeConversionLossKind.Approximation, root);
        foreach (BrowserBookmarkNode node in bookmarks.Nodes().Where(IsDropped)) {
            findings.Add(node is BrowserBookmarkSeparator ? $"{Name} have no separators" : $"{Name} reject the address, so the bookmark is left out",
                OfficeConversionLossKind.Omission, node);
        }
        return bookmarks.Adapted(IsDropped, bookmarks.Menu, bookmarks.ReadingList);
    }

    private static bool IsDropped(BrowserBookmarkNode node) => node is BrowserBookmarkSeparator || node is BrowserBookmark bookmark && !IsAcceptedAddress(bookmark.Url);

    private byte[] Write(BrowserBookmarks source) {
        BrowserBookmarks bookmarks = Adapt(source, _findings);
        ChromiumFileState state = bookmarks.Chromium ?? new ChromiumFileState();
        foreach (KeyValuePair<string, JsonData> extra in state.ExtraRoots) Reserve(extra.Value);
        // Ids the file already has stay; new ones continue after the largest, so an id is never given twice.
        _nextId = _ids.Concat(bookmarks.Nodes().Select(StoredId).OfType<long>()).Max() + 1;

        var roots = new List<KeyValuePair<string, JsonData>> {
            Field(ChromiumFormat.Toolbar, Root(bookmarks.Toolbar, ChromiumFormat.Toolbar)),
            Field(ChromiumFormat.Other, Root(bookmarks.Other, ChromiumFormat.Other)),
            Field(ChromiumFormat.Mobile, Root(bookmarks.Mobile, ChromiumFormat.Mobile))
        };
        JsonData[] hashed = roots.Select(root => root.Value)
            .Concat(state.ChecksumCoversExtraRoots ? state.ExtraRoots.Select(root => root.Value).Where(ChromiumFormat.IsFolder) : Array.Empty<JsonData>()).ToArray();
        roots.AddRange(state.ExtraRoots);

        var members = new List<KeyValuePair<string, JsonData>> { Field("checksum", ChromiumFormat.Checksum(ChromiumFormat.Md5(), hashed)) };
        if (state.HasSha256) members.Add(Field("checksum_sha256", ChromiumFormat.Checksum(System.Security.Cryptography.SHA256.Create(), hashed)));
        members.Add(Field("roots", JsonData.CreateObject(roots)));
        members.Add(Field("version", 1));
        return Bytes(JsonData.CreateObject(members));
    }

    private void Reserve(JsonData node) {
        if (node.Kind == JsonDataKind.Array) {
            foreach (JsonData item in node.Items) Reserve(item);
        } else if (node.Kind == JsonDataKind.Object) {
            if (node.Text("id") is { } id && long.TryParse(id, NumberStyles.None, CultureInfo.InvariantCulture, out long value)) _ids.Add(value);
            if (node.Text("guid") is { } guid) _guids.Add(guid);
            foreach (KeyValuePair<string, JsonData> property in node.Properties) Reserve(property.Value);
        }
    }

    private static long? StoredId(BrowserBookmarkNode node) =>
        node.Native is { Format: NativeFormat.Chromium } native && native.Find("id") is { Kind: JsonDataKind.String } id
        && long.TryParse(id.GetString(), NumberStyles.None, CultureInfo.InvariantCulture, out long value) && value is > 0 and < long.MaxValue / 4 ? value : null;

    private JsonData Root(BrowserBookmarkFolder folder, string name) {
        KeyValuePair<long, string> fixedIds = ChromiumFormat.RootIds[name];
        return Node(folder, fixedIds.Key, fixedIds.Value, 0);
    }

    private JsonData Child(BrowserBookmarkNode node, int depth) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (node is BrowserBookmark bookmark) {
            if (bookmark.Tags.Count > 0) _findings.Add($"{Name} have no tags", OfficeConversionLossKind.Omission, node);
            if (!string.IsNullOrEmpty(bookmark.Keyword)) _findings.Add($"{Name} have no bookmark keywords", OfficeConversionLossKind.Omission, node);
            if (!string.IsNullOrEmpty(bookmark.Description)) _findings.Add($"{Name} have no bookmark descriptions", OfficeConversionLossKind.Omission, node);
            if (bookmark.Modified != null) _findings.Add($"{Name} keep no change date for bookmarks", OfficeConversionLossKind.Omission, node);
        }
        long id = StoredId(node) is { } stored && _ids.Add(stored) ? stored : _nextId++;
        string? guid = node.Native is { Format: NativeFormat.Chromium } native && native.Find("guid") is { Kind: JsonDataKind.String } value ? value.GetString() : null;
        if (guid == null || !Guid.TryParseExact(guid, "D", out _) || guid != guid.ToLowerInvariant() || !_guids.Add(guid)) _guids.Add(guid = Guid.NewGuid().ToString("D"));
        return Node(node, id, guid, depth);
    }

    private JsonData Node(BrowserBookmarkNode node, long id, string guid, int depth) {
        var fields = new List<KeyValuePair<string, JsonData>>();
        if (node is BrowserBookmarkFolder folder) {
            if (depth > ChromiumFormat.DeepestFolder)
                throw new NotSupportedException($"{Name} can't read bookmark folders nested deeper than {ChromiumFormat.DeepestFolder} levels, and would lose the whole file.");
            fields.Add(Field("children", JsonData.CreateArray(folder.Children.Select(child => Child(child, depth + 1)).ToArray())));
            fields.Add(Field("date_modified", Date(node.Modified)));
        }
        fields.Add(Field("date_added", Date(node.Added)));
        fields.Add(Field("guid", guid));
        fields.Add(Field("id", id.ToString(CultureInfo.InvariantCulture)));
        fields.Add(Field("name", node.Title));
        fields.Add(Field("type", node is BrowserBookmark ? "url" : "folder"));
        if (node is BrowserBookmark bookmark) fields.Add(Field("url", bookmark.Url));
        if (node.Native is { Format: NativeFormat.Chromium } native) fields.AddRange(native.Values.Where(value => value.Key is not ("id" or "guid")));
        else _findings.AddNativeLoss(node, Name);
        fields.Sort(static (left, right) => string.CompareOrdinal(left.Key, right.Key));
        return JsonData.CreateObject(fields);
    }

    private static string Date(DateTimeOffset? value) =>
        value is { } date ? Math.Max(0, BookmarkText.ToWindowsMicroseconds(date)).ToString(CultureInfo.InvariantCulture) : "0";

    /// <summary>Whether the browser's address parser takes the text. It drops the bookmark otherwise.</summary>
    private static bool IsAcceptedAddress(string url) {
        string? scheme = BookmarkText.Scheme(url);
        // Saved searches of Firefox mean nothing elsewhere.
        if (scheme is null or "place") return false;
        if (scheme is not ("http" or "https" or "ftp" or "ws" or "wss")) return true;
        string rest = url.Substring(scheme.Length + 1).TrimStart('/', '\\');
        int end = rest.IndexOfAny(new[] { '/', '\\', '?', '#' });
        string host = end < 0 ? rest : rest.Substring(0, end);
        host = host.Substring(host.LastIndexOf('@') + 1);
        return host.Length > 0 && host[0] != ':' && host.IndexOfAny(new[] { ' ', '<', '>', '^', '|', '\t', '\n', '\r', '\0' }) < 0;
    }
}
