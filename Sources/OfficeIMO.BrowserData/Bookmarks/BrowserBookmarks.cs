namespace OfficeIMO.BrowserData;

/// <summary>The bookmarks of one browser profile or bookmark file.</summary>
/// <remarks>
/// Every browser keeps a few fixed top folders. Each has its own property here, and a format without one of them stores it as
/// an ordinary folder, which the save reports.
/// </remarks>
public sealed partial class BrowserBookmarks : IDisposable {
    internal const string ToolbarName = "Bookmarks bar", MenuName = "Bookmarks Menu", OtherName = "Other bookmarks", MobileName = "Mobile bookmarks",
        ReadingListName = "Reading List";

    private const int RootCount = 5;

    private static readonly string[] RootNames = { ToolbarName, MenuName, OtherName, MobileName, ReadingListName };

    private readonly BrowserBookmarkFolder[] _roots;

    private BrowserBookmarks(string toolbarTitle = ToolbarName) {
        _roots = RootNames.Select(static title => new BrowserBookmarkFolder(0) { Title = title }).ToArray();
        Toolbar.Title = toolbarTitle;
    }

    /// <summary>The name this library gives a top folder when the source has none.</summary>
    internal static string NameOf(BrowserBookmarks bookmarks, BrowserBookmarkFolder root) => RootNames[Array.IndexOf(bookmarks._roots, root)];

    /// <summary>Creates an empty set of bookmarks.</summary>
    /// <param name="options">Starting content, or null for the defaults.</param>
    public static BrowserBookmarks Create(BrowserBookmarksCreateOptions? options = null) => new(options?.ToolbarTitle ?? ToolbarName);

    /// <summary>Releases the bookmarks. They hold no open files or streams.</summary>
    public void Dispose() { }

    /// <summary>The bookmarks bar, called favorites bar in Edge and Favorites in Safari.</summary>
    public BrowserBookmarkFolder Toolbar => _roots[0];

    /// <summary>The bookmarks menu of Firefox and Safari.</summary>
    public BrowserBookmarkFolder Menu => _roots[1];

    /// <summary>Other bookmarks, the default place outside the toolbar.</summary>
    public BrowserBookmarkFolder Other => _roots[2];

    /// <summary>Bookmarks synced from a phone.</summary>
    public BrowserBookmarkFolder Mobile => _roots[3];

    /// <summary>Safari's reading list.</summary>
    public BrowserBookmarkFolder ReadingList => _roots[4];

    /// <summary>The five top folders, empty ones included.</summary>
    public IReadOnlyList<BrowserBookmarkFolder> Roots => _roots;

    /// <summary>
    /// The format these bookmarks were read from, or null for new ones. Firefox's database counts as
    /// <see cref="BrowserBookmarkFormat.FirefoxJson"/>, which holds the same.
    /// </summary>
    public BrowserBookmarkFormat? SourceFormat { get; internal set; }

    /// <summary>Findings of the load, such as entries that couldn't be read.</summary>
    internal List<OfficeDiagnostic> LoadDiagnostics { get; } = new();

    /// <summary>Whether the source file held sync data. The data itself is never read.</summary>
    internal bool HasSyncData { get; set; }

    /// <summary>What a Chromium file holds besides the model, or null.</summary>
    internal ChromiumFileState? Chromium { get; set; }

    /// <summary>Gets every bookmark, without folders and separators, in order.</summary>
    public IReadOnlyList<BrowserBookmark> GetBookmarks() => Nodes().OfType<BrowserBookmark>().ToArray();

    internal IEnumerable<BrowserBookmarkNode> Nodes() => _roots.SelectMany(root => root.Descendants());

    /// <summary>Finds bookmarks that lead to the same address.</summary>
    /// <remarks>
    /// Addresses match when they differ only in the case of the scheme and host, a default port, or a missing "/" after the host.
    /// The path, query and fragment have to be equal, and <c>http</c> and <c>https</c> count as different.
    /// </remarks>
    public IReadOnlyList<BrowserBookmarkDuplicate> FindDuplicates() =>
        GetBookmarks().GroupBy(bookmark => BookmarkText.ComparisonKey(bookmark.Url), StringComparer.Ordinal)
            .Where(group => group.Skip(1).Any())
            .Select(group => new BrowserBookmarkDuplicate(group.Key, group.ToArray())).ToArray();

    /// <summary>Adds the bookmarks of <paramref name="source"/> that aren't here yet.</summary>
    /// <remarks>
    /// Folders match by name within the same parent. A bookmark whose address is already anywhere in these bookmarks, compared as
    /// in <see cref="FindDuplicates"/>, is left out and listed in the result, so merging the same source twice adds nothing.
    /// </remarks>
    /// <param name="source">Bookmarks to add. They don't change.</param>
    public BrowserBookmarkChanges Merge(BrowserBookmarks source) => Merge(source, null);

    internal BrowserBookmarkChanges Merge(BrowserBookmarks source, IEnumerable<BrowserBookmark>? alsoPresent) {
        ArgumentNullException.ThrowIfNull(source);
        if (ReferenceEquals(source, this)) throw new ArgumentException("Bookmarks can't be merged into themselves.", nameof(source));
        var merge = new BookmarkMerge(GetBookmarks().Concat(alsoPresent ?? Array.Empty<BrowserBookmark>()));
        for (int root = 0; root < _roots.Length; root++) merge.Run(source._roots[root], _roots[root], isNew: false);
        return new BrowserBookmarkChanges(merge.Added, merge.AlreadyPresent);
    }

    /// <summary>Replaces all bookmarks with copies of <paramref name="source"/>'s, and compares the two by folder, title and address.</summary>
    internal BrowserBookmarkChanges ReplaceWith(BrowserBookmarks source) {
        // Folders with the same names above them count as the same place.
        var places = new Dictionary<(int Parent, string Title), int>();
        BrowserBookmarkNode[] before = Nodes().ToArray();
        var left = new Dictionary<(Type, int, string, string?), Queue<BrowserBookmarkNode>>();
        for (int root = 0; root < _roots.Length; root++) {
            foreach (var entry in Identified(_roots[root], root, places)) {
                if (!left.TryGetValue(entry.Key, out Queue<BrowserBookmarkNode>? same)) left[entry.Key] = same = new Queue<BrowserBookmarkNode>();
                same.Enqueue(entry.Node);
            }
        }
        var kept = new HashSet<BrowserBookmarkNode>();
        var present = new List<BrowserBookmark>();
        var added = new List<BrowserBookmarkNode>();
        for (int root = 0; root < _roots.Length; root++) {
            foreach (var (node, key) in Identified(source._roots[root], root, places)) {
                if (left.TryGetValue(key, out Queue<BrowserBookmarkNode>? same) && same.Count > 0) {
                    kept.Add(same.Dequeue());
                    if (node is BrowserBookmark bookmark) present.Add(bookmark);
                } else added.Add(node);
            }
        }
        var changes = new BrowserBookmarkChanges(added, present, before.Where(node => !kept.Contains(node)).ToArray());
        CopyFrom(source);
        return changes;
    }

    // A top folder is known by its position, because its title differs between browsers and languages.
    private static IEnumerable<(BrowserBookmarkNode Node, (Type, int, string, string?) Key)> Identified(BrowserBookmarkFolder folder, int place,
        Dictionary<(int Parent, string Title), int> places) {
        foreach (BrowserBookmarkNode node in folder.Children) {
            yield return (node, (node.GetType(), place, node.Title, (node as BrowserBookmark)?.Url));
            if (node is not BrowserBookmarkFolder nested) continue;
            if (!places.TryGetValue((place, nested.Title), out int inside)) places.Add((place, nested.Title), inside = RootCount + places.Count);
            foreach (var entry in Identified(nested, inside, places)) yield return entry;
        }
    }

    private void CopyFrom(BrowserBookmarks source) {
        for (int root = 0; root < _roots.Length; root++) {
            _roots[root].Clear();
            foreach (BrowserBookmarkNode child in source._roots[root].Children) _roots[root].AddCopy(child);
        }
    }

    /// <summary>Adds copies of everything in <paramref name="source"/>, duplicates included.</summary>
    internal void Append(BrowserBookmarks source) {
        for (int root = 0; root < _roots.Length; root++)
            foreach (BrowserBookmarkNode child in source._roots[root].Children) _roots[root].AddCopy(child);
    }

    /// <summary>
    /// These bookmarks without the items a target can't hold, and with the given top folders turned into ordinary folders of
    /// <see cref="Other"/>. Returns this instance when there is nothing to change.
    /// </summary>
    internal BrowserBookmarks Adapted(Predicate<BrowserBookmarkNode> isDropped, params BrowserBookmarkFolder[] roots) {
        if (roots.All(root => root.Children.Count == 0) && !Nodes().Any(node => isDropped(node))) return this;
        var copy = new BrowserBookmarks { SourceFormat = SourceFormat, Chromium = Chromium };
        for (int root = 0; root < _roots.Length; root++) {
            BrowserBookmarkFolder source = _roots[root], target = copy._roots[root];
            (target.Title, target.Added, target.Modified, target.Native) = (source.Title, source.Added, source.Modified, source.Native);
        }
        copy.CopyFrom(this);
        foreach (BrowserBookmarkFolder root in roots.Where(root => root.Children.Count > 0)) {
            copy._roots[Array.IndexOf(_roots, root)].Clear();
            BrowserBookmarkFolder folder = copy.Other.AddFolder(root.Title);
            (folder.Added, folder.Modified, folder.Native) = (root.Added, root.Modified, root.Native);
            foreach (BrowserBookmarkNode child in root.Children) folder.AddCopy(child);
        }
        foreach (BrowserBookmarkFolder root in copy._roots) root.RemoveAll(isDropped);
        return copy;
    }

    private sealed class BookmarkMerge {
        private readonly HashSet<string> _present;

        internal BookmarkMerge(IEnumerable<BrowserBookmark> present) =>
            _present = new HashSet<string>(present.Select(bookmark => BookmarkText.ComparisonKey(bookmark.Url)), StringComparer.Ordinal);

        internal List<BrowserBookmarkNode> Added { get; } = new();

        internal List<BrowserBookmark> AlreadyPresent { get; } = new();

        internal void Run(BrowserBookmarkFolder source, BrowserBookmarkFolder target, bool isNew) {
            // Two source folders with one name go to two target folders, so the first merge doesn't join them.
            var existing = target.Children.OfType<BrowserBookmarkFolder>().GroupBy(folder => folder.Title, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => new Queue<BrowserBookmarkFolder>(group), StringComparer.Ordinal);
            foreach (BrowserBookmarkNode child in source.Children) {
                switch (child) {
                    case BrowserBookmark bookmark:
                        if (_present.Contains(BookmarkText.ComparisonKey(bookmark.Url))) AlreadyPresent.Add(bookmark);
                        else Added.Add(target.AddCopy(bookmark));
                        break;
                    case BrowserBookmarkFolder folder when existing.TryGetValue(folder.Title, out Queue<BrowserBookmarkFolder>? same) && same.Count > 0:
                        Run(folder, same.Dequeue(), isNew: false);
                        break;
                    case BrowserBookmarkFolder folder:
                        AddFolder(folder, target);
                        break;
                    // A separator has nothing to recognize it by later, so it only comes along with a new folder.
                    case BrowserBookmarkSeparator when isNew:
                        Added.Add(target.AddCopy(child));
                        break;
                }
            }
        }

        private void AddFolder(BrowserBookmarkFolder source, BrowserBookmarkFolder target) {
            int before = Added.Count;
            BrowserBookmarkFolder folder = target.AddShell(source);
            Added.Add(folder);
            Run(source, folder, isNew: true);
            if (source.Children.Count == 0 || Added.FindIndex(before + 1, node => node is not BrowserBookmarkSeparator) >= 0) return;
            target.Remove(folder);
            Added.RemoveRange(before, Added.Count - before);
        }
    }
}
