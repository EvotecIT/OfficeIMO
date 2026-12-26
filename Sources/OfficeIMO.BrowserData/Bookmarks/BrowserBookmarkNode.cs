namespace OfficeIMO.BrowserData;

/// <summary>A bookmark, folder or separator.</summary>
public abstract class BrowserBookmarkNode {
    private string _title = string.Empty;

    private protected BrowserBookmarkNode() { }

    /// <summary>The displayed name. Text that isn't valid Unicode is replaced with U+FFFD.</summary>
    public string Title {
        get => _title;
        set => _title = BookmarkText.Valid(value ?? throw new ArgumentNullException(nameof(value)));
    }

    /// <summary>When the item was added, or null when the source doesn't say.</summary>
    public DateTimeOffset? Added { get; set; }

    /// <summary>When the item last changed, or null when the source doesn't say.</summary>
    public DateTimeOffset? Modified { get; set; }

    /// <summary>The folder holding this item, or null for a root folder and a removed item.</summary>
    public BrowserBookmarkFolder? Parent { get; internal set; }

    /// <summary>Fields of the source format that the model doesn't name, written back only to the same format.</summary>
    internal NativeFields? Native { get; set; }

    internal abstract BrowserBookmarkNode Copy();

    private protected T CopyTo<T>(T copy) where T : BrowserBookmarkNode {
        (copy._title, copy.Added, copy.Modified, copy.Native) = (_title, Added, Modified, Native);
        return copy;
    }

    /// <summary>
    /// The folder names above this item, starting with the top folder, joined with "/". A "/" inside a name is written as "\/".
    /// Empty for a top folder and a removed item.
    /// </summary>
    public string FolderPath {
        get {
            var names = new List<string>();
            for (BrowserBookmarkFolder? folder = Parent; folder != null; folder = folder.Parent) names.Add(BookmarkText.PathSegment(folder.Title));
            names.Reverse();
            return string.Join("/", names);
        }
    }
}

/// <summary>A separator line between bookmarks.</summary>
public sealed class BrowserBookmarkSeparator : BrowserBookmarkNode {
    internal BrowserBookmarkSeparator() { }

    internal override BrowserBookmarkNode Copy() => CopyTo(new BrowserBookmarkSeparator());
}

/// <summary>A bookmarked address.</summary>
public sealed class BrowserBookmark : BrowserBookmarkNode {
    private string _url;

    internal BrowserBookmark(string url) => _url = BookmarkText.Valid(url ?? throw new ArgumentNullException(nameof(url)));

    /// <summary>A bookmark whose address went through <see cref="BookmarkText.Valid"/> before.</summary>
    internal static BrowserBookmark FromValidAddress(string title, string url) => new(string.Empty) { Title = title, _url = url };

    /// <summary>The address as text. It can use any scheme, <c>javascript:</c> and <c>data:</c> included, and is never opened.</summary>
    public string Url {
        get => _url;
        set => _url = BookmarkText.Valid(value ?? throw new ArgumentNullException(nameof(value)));
    }

    /// <summary>Tags, as Firefox has them.</summary>
    public IList<string> Tags { get; } = new List<string>();

    /// <summary>The word that opens the bookmark from the address bar in Firefox, or null.</summary>
    public string? Keyword { get; set; }

    /// <summary>A description, or the preview text of a Safari reading list item, or null.</summary>
    public string? Description { get; set; }

    internal override BrowserBookmarkNode Copy() {
        BrowserBookmark copy = CopyTo(new BrowserBookmark(_url) { Keyword = Keyword, Description = Description });
        foreach (string tag in Tags) copy.Tags.Add(tag);
        return copy;
    }
}

/// <summary>A folder of bookmarks, folders and separators.</summary>
public sealed class BrowserBookmarkFolder : BrowserBookmarkNode {
    /// <summary>Folders below this level can't be added, which keeps every walk over the tree bounded.</summary>
    internal const int DeepestLevel = 200;

    private readonly List<BrowserBookmarkNode> _children = new();
    private readonly int _level;

    internal BrowserBookmarkFolder(int level) => _level = level;

    /// <summary>The items in order.</summary>
    public IReadOnlyList<BrowserBookmarkNode> Children => _children;

    /// <summary>Adds a bookmark.</summary>
    /// <param name="title">Displayed name.</param>
    /// <param name="url">Address, kept as text.</param>
    /// <param name="index">Position in <see cref="Children"/>, or null for the end.</param>
    public BrowserBookmark AddBookmark(string title, string url, int? index = null) => Add(new BrowserBookmark(url) { Title = title }, index);

    /// <summary>Adds a folder.</summary>
    /// <param name="title">Displayed name.</param>
    /// <param name="index">Position in <see cref="Children"/>, or null for the end.</param>
    public BrowserBookmarkFolder AddFolder(string title, int? index = null) {
        if (_level >= DeepestLevel) throw new InvalidOperationException($"Bookmark folders can't be nested deeper than {DeepestLevel} levels.");
        return Add(new BrowserBookmarkFolder(_level + 1) { Title = title }, index);
    }

    /// <summary>Adds a separator.</summary>
    /// <param name="index">Position in <see cref="Children"/>, or null for the end.</param>
    public BrowserBookmarkSeparator AddSeparator(int? index = null) => Add(new BrowserBookmarkSeparator(), index);

    /// <summary>Removes an item from this folder.</summary>
    /// <param name="node">The item to remove.</param>
    /// <returns>False when the item isn't in this folder.</returns>
    public bool Remove(BrowserBookmarkNode node) {
        if (!_children.Remove(node ?? throw new ArgumentNullException(nameof(node)))) return false;
        node.Parent = null;
        return true;
    }

    internal T Add<T>(T node, int? index = null) where T : BrowserBookmarkNode {
        if (index is { } position) _children.Insert(position, node);
        else _children.Add(node);
        node.Parent = this;
        return node;
    }

    internal void Clear() {
        foreach (BrowserBookmarkNode child in _children) child.Parent = null;
        _children.Clear();
    }

    /// <summary>Removes every matching item at any level, with what it holds.</summary>
    internal void RemoveAll(Predicate<BrowserBookmarkNode> match) {
        _children.RemoveAll(match);
        foreach (BrowserBookmarkFolder folder in _children.OfType<BrowserBookmarkFolder>()) folder.RemoveAll(match);
    }

    /// <summary>Copies an item with everything below it to the end of this folder.</summary>
    internal BrowserBookmarkNode AddCopy(BrowserBookmarkNode source) {
        if (source is not BrowserBookmarkFolder folder) return Add(source.Copy());
        BrowserBookmarkFolder copy = AddShell(folder);
        foreach (BrowserBookmarkNode child in folder._children) copy.AddCopy(child);
        return copy;
    }

    /// <summary>Copies a folder without its items to the end of this folder.</summary>
    internal BrowserBookmarkFolder AddShell(BrowserBookmarkFolder source) => source.CopyTo(AddFolder(source.Title));

    internal override BrowserBookmarkNode Copy() => throw new NotSupportedException("Folders are copied into a parent.");

    /// <summary>Every item below this folder, parents before their children.</summary>
    internal IEnumerable<BrowserBookmarkNode> Descendants() {
        var pending = new Stack<IEnumerator<BrowserBookmarkNode>>();
        pending.Push(_children.GetEnumerator());
        while (pending.Count > 0) {
            if (!pending.Peek().MoveNext()) {
                pending.Pop();
                continue;
            }
            BrowserBookmarkNode node = pending.Peek().Current;
            yield return node;
            if (node is BrowserBookmarkFolder folder) pending.Push(folder._children.GetEnumerator());
        }
    }
}
