namespace OfficeIMO.BrowserData;

/// <summary>
/// What each format has no place for. Every writer reports it by this one rule. What depends on a value, such as a comma in a
/// tag, is reported where it's written.
/// </summary>
internal sealed class FormatLosses {
    [Flags]
    private enum Missing {
        Nothing = 0, Separators = 1, SeparatorFields = 2, EmptyFolders = 4, Tags = 8, Keywords = 16, Descriptions = 32,
        BookmarkAdded = 64, FolderAdded = 128, BookmarkModified = 256, FolderModified = 512
    }

    private static readonly FormatLosses Html = new("Bookmark HTML files", NativeFormat.Html, 1970, Missing.SeparatorFields);
    private static readonly FormatLosses Firefox = new("Firefox backups", NativeFormat.Firefox, 1970, Missing.Nothing);
    private static readonly FormatLosses Csv = new("CSV files", null, 1, Missing.Separators | Missing.EmptyFolders | Missing.FolderAdded | Missing.FolderModified);
    private static readonly FormatLosses Markdown = new("Markdown lists", null, 1,
        Missing.Separators | Missing.Tags | Missing.Keywords | Missing.BookmarkAdded | Missing.FolderAdded | Missing.BookmarkModified | Missing.FolderModified);
    private static readonly FormatLosses Opml = new("OPML files", null, 1, Missing.Separators | Missing.Keywords | Missing.BookmarkModified | Missing.FolderModified);

    internal static readonly FormatLosses Chromium = new("Chromium browsers", NativeFormat.Chromium, 1601,
        Missing.Separators | Missing.Tags | Missing.Keywords | Missing.Descriptions | Missing.BookmarkModified);

    private readonly string _name;
    private readonly NativeFormat? _native;
    private readonly DateTimeOffset _earliest;
    private readonly Missing _missing;

    private FormatLosses(string name, NativeFormat? native, int firstYear, Missing missing) =>
        (_name, _native, _earliest, _missing) = (name, native, new DateTimeOffset(firstYear, 1, 1, 0, 0, 0, TimeSpan.Zero), missing);

    internal static void Report(BrowserBookmarks bookmarks, BrowserBookmarkFormat format, BookmarkFindings findings) {
        FormatLosses losses = format switch {
            BrowserBookmarkFormat.NetscapeHtml => Html,
            BrowserBookmarkFormat.ChromiumJson => Chromium,
            BrowserBookmarkFormat.FirefoxJson or BrowserBookmarkFormat.FirefoxJsonLz4 => Firefox,
            BrowserBookmarkFormat.Csv => Csv,
            BrowserBookmarkFormat.Markdown => Markdown,
            _ => Opml
        };
        foreach (BrowserBookmarkFolder root in bookmarks.Roots) losses.AddRoot(bookmarks, root, findings);
        losses.AddItems(bookmarks.Nodes(), findings);
    }

    /// <summary>
    /// Reports what a restore leaves behind of the source's top folders. A browser has its own, which always have dates, so other
    /// dates are no loss.
    /// </summary>
    /// <param name="source">The bookmarks to restore.</param>
    /// <param name="target">The bookmarks whose top folders stay.</param>
    /// <param name="adapted">The source's top folders that become ordinary folders, which report their own.</param>
    /// <param name="findings">Receives the report.</param>
    internal static void ReportKeptRoots(BrowserBookmarks source, BrowserBookmarks target, IReadOnlyCollection<BrowserBookmarkFolder> adapted, BookmarkFindings findings) {
        foreach (var (from, to) in source.Roots.Zip(target.Roots, static (from, to) => (from, to)).Where(pair => !adapted.Contains(pair.from))) {
            if (from.Added != null && from.Added != to.Added || from.Modified != null && from.Modified != to.Modified)
                findings.Add("The browser's top folders keep their own dates", OfficeConversionLossKind.None, from, severity: OfficeDiagnosticSeverity.Information);
            foreach (string name in from.Native?.SetOnTopFolder ?? Array.Empty<string>())
                if (!JsonData.DeepEquals(from.Native!.Find(name), to.Native?.Find(name)))
                    findings.Add($"The browser's top folders don't take the source's \"{name}\" field", OfficeConversionLossKind.Omission, from);
        }
    }

    /// <summary>Reports what the items below the top folders lose.</summary>
    internal void AddItems(IEnumerable<BrowserBookmarkNode> nodes, BookmarkFindings findings) {
        BrowserBookmarkNode[] all = nodes.ToArray();
        // A table names a folder only in the rows of the bookmarks below it.
        var named = new HashSet<BrowserBookmarkFolder>();
        if (Lacks(Missing.EmptyFolders)) {
            foreach (BrowserBookmark bookmark in all.OfType<BrowserBookmark>())
                for (BrowserBookmarkFolder? folder = bookmark.Parent; folder != null && named.Add(folder); folder = folder.Parent) { }
        }
        foreach (BrowserBookmarkNode node in all) {
            switch (node) {
                case BrowserBookmarkSeparator:
                    if (Lacks(Missing.Separators)) {
                        Add("separators", node, findings);
                        continue;
                    }
                    AddFields(node, Lacks(Missing.SeparatorFields), Lacks(Missing.SeparatorFields), "dates of separators", "dates of separators", !Lacks(Missing.SeparatorFields), findings);
                    break;
                case BrowserBookmark bookmark:
                    if (Lacks(Missing.Tags) && bookmark.Tags.Count > 0) Add("tags", node, findings);
                    if (Lacks(Missing.Keywords) && !string.IsNullOrEmpty(bookmark.Keyword)) Add("bookmark keywords", node, findings);
                    if (Lacks(Missing.Descriptions) && !string.IsNullOrEmpty(bookmark.Description)) Add("bookmark descriptions", node, findings);
                    AddFields(node, Lacks(Missing.BookmarkAdded), Lacks(Missing.BookmarkModified), "bookmark dates", "change dates of bookmarks", true, findings);
                    break;
                case BrowserBookmarkFolder folder:
                    if (Lacks(Missing.EmptyFolders) && !named.Contains(folder)) Add("empty folders", node, findings);
                    AddFolderFields(folder, findings);
                    break;
            }
        }
    }

    private void AddRoot(BrowserBookmarks bookmarks, BrowserBookmarkFolder root, BookmarkFindings findings) {
        if (IsWritten(bookmarks, root)) {
            AddFolderFields(root, findings);
            return;
        }
        if (root.Title != BrowserBookmarks.NameOf(bookmarks, root)) Add("name for this top folder", root, findings);
        AddFields(root, true, true, "dates for this top folder", "dates for this top folder", false, findings);
    }

    /// <summary>Whether the top folder has an entry of its own, and not only its content or nothing at all.</summary>
    private bool IsWritten(BrowserBookmarks bookmarks, BrowserBookmarkFolder root) {
        if (this == Firefox && root != bookmarks.ReadingList || this == Chromium && root != bookmarks.Menu && root != bookmarks.ReadingList) return true;
        if (this == Csv) return root.Descendants().Any(static node => node is BrowserBookmark);
        return root.Children.Count > 0 && (this != Html || root != NetscapeBookmarkWriter.Unmarked(bookmarks));
    }

    private void AddFolderFields(BrowserBookmarkFolder folder, BookmarkFindings findings) =>
        AddFields(folder, Lacks(Missing.FolderAdded), Lacks(Missing.FolderModified), "folder dates", Lacks(Missing.FolderAdded) ? "folder dates" : "change dates of folders", true, findings);

    private void AddFields(BrowserBookmarkNode node, bool lacksAdded, bool lacksModified, string added, string modified, bool holdsNative, BookmarkFindings findings) {
        bool isAddedLost = lacksAdded && node.Added != null, isModifiedLost = lacksModified && node.Modified != null;
        if (isAddedLost) Add(added, node, findings);
        if (isModifiedLost && !(isAddedLost && added == modified)) Add(modified, node, findings);
        // Browsers store the first moment as zero, which means no date. Text holds every date there is.
        if (_earliest != DateTimeOffset.MinValue && (!lacksAdded && node.Added <= _earliest || !lacksModified && node.Modified <= _earliest))
            Add("dates before " + _earliest.Year.ToString(CultureInfo.InvariantCulture), node, findings);
        if (node.Native == null || holdsNative && node.Native.Format == _native) return;
        foreach (string name in node.Native.Meaningful) Add($"place for the source's \"{name}\" field", node, findings);
    }

    private bool Lacks(Missing part) => (_missing & part) != 0;

    private void Add(string what, BrowserBookmarkNode node, BookmarkFindings findings) => findings.Add($"{_name} have no {what}", OfficeConversionLossKind.Omission, node);
}
