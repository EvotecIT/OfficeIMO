namespace OfficeIMO.BrowserData;

/// <summary>What a merge or restore changes.</summary>
public sealed class BrowserBookmarkChanges {
    internal BrowserBookmarkChanges(IReadOnlyList<BrowserBookmarkNode> added, IReadOnlyList<BrowserBookmark> alreadyPresent,
        IReadOnlyList<BrowserBookmarkNode>? removed = null) {
        Added = added;
        AlreadyPresent = alreadyPresent;
        Removed = removed ?? Array.Empty<BrowserBookmarkNode>();
    }

    /// <summary>Bookmarks, folders and separators the target gains.</summary>
    public IReadOnlyList<BrowserBookmarkNode> Added { get; }

    /// <summary>Bookmarks whose address the target already had. A merge leaves the target's own copy as it is.</summary>
    public IReadOnlyList<BrowserBookmark> AlreadyPresent { get; }

    /// <summary>Bookmarks, folders and separators the target loses. A merge removes nothing.</summary>
    public IReadOnlyList<BrowserBookmarkNode> Removed { get; }
}

/// <summary>Bookmarks that lead to the same address.</summary>
public sealed class BrowserBookmarkDuplicate {
    internal BrowserBookmarkDuplicate(string url, IReadOnlyList<BrowserBookmark> bookmarks) => (Url, Bookmarks) = (url, bookmarks);

    /// <summary>The address in the form used for the comparison.</summary>
    public string Url { get; }

    /// <summary>The bookmarks with this address, in document order. Remove one with <see cref="BrowserBookmarkFolder.Remove"/> on its parent.</summary>
    public IReadOnlyList<BrowserBookmark> Bookmarks { get; }
}
