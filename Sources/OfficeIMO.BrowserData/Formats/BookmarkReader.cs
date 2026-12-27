namespace OfficeIMO.BrowserData;

/// <summary>Detects a bookmark file's format and reads it.</summary>
internal static class BookmarkReader {
    private static readonly byte[] BinaryPropertyList = Encoding.ASCII.GetBytes("bplist");

    internal static BrowserBookmarks Read(byte[] bytes, BrowserBookmarksLoadOptions options, CancellationToken cancellationToken, BookmarkCount? count = null) {
        cancellationToken.ThrowIfCancellationRequested();
        var building = new BookmarkBuilder(options, count ?? new BookmarkCount(), cancellationToken);
        BrowserBookmarkFormat format = options.Format ?? Detect(bytes, options.Encoding);
        switch (format) {
            case BrowserBookmarkFormat.NetscapeHtml:
                NetscapeBookmarkReader.Read(bytes, options.Encoding, building);
                break;
            case BrowserBookmarkFormat.ChromiumJson:
                ChromiumBookmarkReader.Read(Json(bytes), building);
                break;
            case BrowserBookmarkFormat.FirefoxJson:
                FirefoxBookmarkReader.Read(Json(bytes), building);
                break;
            case BrowserBookmarkFormat.FirefoxJsonLz4:
                FirefoxBookmarkReader.Read(Json(MozillaLz4.Decode(bytes, options.MaxInputBytes, cancellationToken)), building);
                break;
            case BrowserBookmarkFormat.SafariPropertyList:
                SafariBookmarkReader.Read(bytes, building);
                break;
            default:
                throw new NotSupportedException($"{format} bookmarks can be written but not read.");
        }
        BrowserBookmarks bookmarks = building.Complete();
        bookmarks.SourceFormat = format;
        return bookmarks;
    }

    private static BrowserBookmarkFormat Detect(byte[] bytes, Encoding? encoding) {
        if (MozillaLz4.HasHeader(bytes)) return BrowserBookmarkFormat.FirefoxJsonLz4;
        if (StartsWith(bytes, BinaryPropertyList)) return BrowserBookmarkFormat.SafariPropertyList;
        string start = Encoding.UTF8.GetString(bytes, 0, Math.Min(bytes.Length, 8192)).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
        if (start.StartsWith("{", StringComparison.Ordinal))
            return JsonMembers.Has(Json(bytes), "roots") ? BrowserBookmarkFormat.ChromiumJson : BrowserBookmarkFormat.FirefoxJson;
        if (start.IndexOf("<plist", StringComparison.Ordinal) >= 0) return BrowserBookmarkFormat.SafariPropertyList;
        // Only HTML can have another encoding, and in UTF-16 its tags look different.
        if (encoding != null) {
            // The part can end inside a character, which a decoder waits for instead of refusing it.
            int length = Math.Min(bytes.Length, 8192);
            var characters = new char[encoding.GetMaxCharCount(length)];
            start = new string(characters, 0, encoding.GetDecoder().GetChars(bytes, 0, length, characters, 0, flush: false));
        }
        if (start.IndexOf("NETSCAPE-Bookmark-file", StringComparison.OrdinalIgnoreCase) >= 0 || start.IndexOf("<DL", StringComparison.OrdinalIgnoreCase) >= 0)
            return BrowserBookmarkFormat.NetscapeHtml;
        throw new InvalidDataException("The file isn't a bookmark file of a supported browser.");
    }

    internal static bool StartsWith(byte[] bytes, byte[] prefix) {
        if (bytes.Length < prefix.Length) return false;
        for (int index = 0; index < prefix.Length; index++)
            if (bytes[index] != prefix[index]) return false;
        return true;
    }

    internal static string Json(byte[] bytes) => new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes).TrimStart('\uFEFF');
}

/// <summary>The items read so far in one load, which can take several files.</summary>
internal sealed class BookmarkCount {
    internal int Items { get; set; }
}

/// <summary>The bookmarks being read, with the caller's limits applied to every item.</summary>
internal sealed class BookmarkBuilder {
    private readonly BrowserBookmarksLoadOptions _options;
    private readonly BookmarkCount _count;

    internal BookmarkBuilder(BrowserBookmarksLoadOptions options, BookmarkCount count, CancellationToken cancellationToken) =>
        (_options, _count, CancellationToken) = (options, count, cancellationToken);

    internal CancellationToken CancellationToken { get; }

    internal int MaxDepth => _options.MaxDepth;
    internal int MaxNodes => _options.MaxNodes;

    internal void CheckPendingNodes(int pending) {
        if (pending > _options.MaxNodes - _count.Items)
            throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxNodes), _options.MaxNodes);
    }

    /// <summary>How many property list values the allowed number of bookmarks can need.</summary>
    internal int MaxValues => (int)Math.Min(int.MaxValue, 1000 + _options.MaxNodes * 64L);

    internal BrowserBookmarks Bookmarks { get; } = BrowserBookmarks.Create();

    internal BookmarkFindings Findings { get; } = new();

    /// <summary>Counts one item. Folders at <paramref name="depth"/> are the root folders' children at 1.</summary>
    internal void Count(int depth = 0) {
        CancellationToken.ThrowIfCancellationRequested();
        if (++_count.Items > _options.MaxNodes)
            throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxNodes), _options.MaxNodes);
        if (depth > _options.MaxDepth)
            throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxDepth), _options.MaxDepth, depth);
    }

    internal BrowserBookmarks Complete() {
        Bookmarks.LoadDiagnostics.AddRange(Findings.Diagnostics);
        return Bookmarks;
    }
}
