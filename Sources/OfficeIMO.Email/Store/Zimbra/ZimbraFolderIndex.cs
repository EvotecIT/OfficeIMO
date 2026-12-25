namespace OfficeIMO.Email.Store;

internal sealed class ZimbraFolderNode {
    internal ZimbraFolderNode(string id, string name) {
        Id = id;
        Name = name;
    }

    internal string Id { get; }
    internal string Name { get; }
    internal ZimbraFolderNode? Parent { get; set; }
    internal EmailStoreSpecialFolderKind Kind { get; set; }
    internal EmailStoreFolderClassificationSource KindSource { get; set; }
    internal string? ContainerClass { get; set; }
    internal bool IsSearch { get; set; }
    internal int ItemCount { get; set; }
}

/// <summary>
/// Builds the folder tree from folder descriptions, and from the directory names of an export that has none.
/// </summary>
internal sealed class ZimbraFolderIndex {
    private const long UserRootId = 1;
    private const long RootId = 11;
    private readonly EmailStoreReaderOptions _options;
    private readonly EmailStoreDiagnosticCollection _diagnostics;
    private readonly List<ZimbraFolderNode> _nodes = new List<ZimbraFolderNode>();
    private readonly Dictionary<long, ZimbraFolderNode> _byNumber = new Dictionary<long, ZimbraFolderNode>();
    private readonly Dictionary<string, ZimbraFolderNode> _byPath = new Dictionary<string, ZimbraFolderNode>(StringComparer.Ordinal);
    private readonly HashSet<string> _directories = new HashSet<string>(StringComparer.Ordinal);
    private ZimbraFolderNode? _root;

    internal ZimbraFolderIndex(ZimbraArchive archive, EmailStoreReaderOptions options, EmailStoreDiagnosticCollection diagnostics) {
        _options = options;
        _diagnostics = diagnostics;
        var described = new List<KeyValuePair<ZimbraArchiveItem, ZimbraFolderNode>>();
        foreach (ZimbraArchiveItem item in archive.Items) {
            if (item.Type == ZimbraItemType.Mountpoint) {
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_ZIMBRA_SHARED_FOLDER",
                    "A folder shared from another mailbox is only a link; its items are not part of the export.",
                    OfficeDiagnosticSeverity.Information, item.Path));
                continue;
            }
            if (item.Type is not (ZimbraItemType.Folder or ZimbraItemType.SearchFolder)) {
                _directories.Add(DirectoryOf(item.Path));
                continue;
            }
            if (item.Id is UserRootId or RootId) continue;
            string name = item.Name ?? NameOf(item.Path);
            string id = item.Id is { } number ? number.ToString(CultureInfo.InvariantCulture) : "/" + item.Path;
            if (item.Id is { } known && _byNumber.ContainsKey(known) || item.Id == null && _byPath.ContainsKey(item.Path)) continue;
            ZimbraFolderNode node = Add(id, name);
            node.IsSearch = item.Type == ZimbraItemType.SearchFolder;
            if (!node.IsSearch) SetKind(node, SystemKind(item.Id), EmailStoreFolderClassificationSource.SourceIdentifier);
            node.ContainerClass = ContainerClass(item.FolderView);
            if (item.Id is { } value) _byNumber[value] = node;
            if (!_byPath.ContainsKey(item.Path)) _byPath[item.Path] = node;
            described.Add(new KeyValuePair<ZimbraArchiveItem, ZimbraFolderNode>(item, node));
        }
        foreach (string directory in archive.Directories) _directories.Add(directory);
        foreach (KeyValuePair<ZimbraArchiveItem, ZimbraFolderNode> pair in described) SetParent(pair.Key, pair.Value);
        LimitDepth(described);
        // Directory members keep empty folders of an export without descriptions.
        foreach (string directory in archive.Directories) ForDirectory(directory);
    }

    internal ZimbraFolderNode ForItem(ZimbraArchiveItem item) => item.FolderId is { } id && _byNumber.TryGetValue(id, out ZimbraFolderNode? node)
        ? node : ForDirectory(DirectoryOf(item.Path));

    /// <summary>Lists parents before their children, otherwise in archive order.</summary>
    internal IReadOnlyList<EmailStoreFolderInfo> Build(string displayName) {
        var result = new List<EmailStoreFolderInfo>(_nodes.Count);
        var children = _nodes.Where(static node => node.Parent != null).ToLookup(static node => node.Parent!);
        var pending = new Stack<ZimbraFolderNode>(_nodes.Where(static node => node.Parent == null).Reverse());
        while (pending.Count > 0) {
            ZimbraFolderNode node = pending.Pop();
            result.Add(new EmailStoreFolderInfo(node.Id, node.Parent?.Id, ReferenceEquals(node, _root) ? displayName : node.Name,
                node.ItemCount, 0, node.Kind, node.KindSource, node.ContainerClass, node.IsSearch));
            foreach (ZimbraFolderNode child in children[node].Reverse()) pending.Push(child);
        }
        return result;
    }

    private void SetParent(ZimbraArchiveItem item, ZimbraFolderNode node) {
        ZimbraFolderNode? parent = null;
        if (item.ParentId is { } id) {
            if (id is UserRootId or RootId) return;
            _byNumber.TryGetValue(id, out parent);
        }
        if (parent == null) {
            string directory = DirectoryOf(item.Path);
            if (directory.Length > 0) parent = ForDirectory(directory);
        }
        int depth = 1;
        for (ZimbraFolderNode? current = parent; current != null; current = current.Parent) {
            if (!ReferenceEquals(current, node) && ++depth <= _options.MaxDirectoryDepth) continue;
            ReportParent(item.Path);
            return;
        }
        node.Parent = parent;
    }

    /// <summary>A child can be described before its parent, so the full depth is known only once every parent is set.</summary>
    private void LimitDepth(List<KeyValuePair<ZimbraArchiveItem, ZimbraFolderNode>> described) {
        var depths = new Dictionary<ZimbraFolderNode, int>();
        var items = described.ToDictionary(static pair => pair.Value, static pair => pair.Key);
        var chain = new Stack<ZimbraFolderNode>();
        foreach (KeyValuePair<ZimbraArchiveItem, ZimbraFolderNode> pair in described) {
            int depth = 0;
            for (ZimbraFolderNode? current = pair.Value; current != null && !depths.TryGetValue(current, out depth); current = current.Parent) chain.Push(current);
            while (chain.Count > 0) {
                ZimbraFolderNode node = chain.Pop();
                if (++depth > _options.MaxDirectoryDepth && items.TryGetValue(node, out ZimbraArchiveItem? item)) {
                    ReportParent(item.Path);
                    node.Parent = null;
                    depth = 1;
                }
                depths[node] = depth;
            }
        }
    }

    private void ReportParent(string path) =>
        _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_ZIMBRA_FOLDER_PARENT_INVALID",
            "A folder is its own ancestor or is nested too deeply; it is shown at the top level.",
            OfficeDiagnosticSeverity.Warning, path));

    private ZimbraFolderNode ForDirectory(string directory, bool canContinue = true) {
        if (directory.Length == 0) return _root ??= Add("/", "Mailbox");
        if (_byPath.TryGetValue(directory, out ZimbraFolderNode? node)) return node;
        // Folders with more than 500 items continue in "Folder!1", "Folder!2" and so on.
        int mark = directory.LastIndexOf('!');
        if (canContinue && mark > 0 && directory[mark - 1] != '/' && mark < directory.Length - 1 &&
            directory.Skip(mark + 1).All(static character => character is >= '0' and <= '9')) {
            string first = directory.Substring(0, mark);
            if (_byPath.ContainsKey(first) || _directories.Contains(first)) return _byPath[directory] = ForDirectory(first, canContinue: false);
        }
        string parentPath = DirectoryOf(directory);
        ZimbraFolderNode? parent = parentPath.Length == 0 ? null : ForDirectory(parentPath);
        // A path can continue below a described folder that is already as deep as allowed.
        int depth = 1;
        for (ZimbraFolderNode? current = parent; current != null; current = current.Parent) depth++;
        if (depth > _options.MaxDirectoryDepth) {
            ReportParent(directory);
            parent = null;
        }
        node = Add("/" + directory, NameOf(directory));
        node.Parent = parent;
        // The names of the built-in folders are fixed, so without descriptions the path identifies them.
        if (parent == null && _byNumber.Count == 0) SetKind(node, SystemKind(directory), EmailStoreFolderClassificationSource.SourcePath);
        return _byPath[directory] = node;
    }

    private ZimbraFolderNode Add(string id, string name) {
        if (_nodes.Count >= _options.MaxFolderCount) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolderCount), _nodes.Count + 1L, _options.MaxFolderCount);
        }
        var node = new ZimbraFolderNode("zimbra:folder:" + id, name);
        _nodes.Add(node);
        return node;
    }

    private static void SetKind(ZimbraFolderNode node, EmailStoreSpecialFolderKind kind, EmailStoreFolderClassificationSource source) {
        node.Kind = kind;
        node.KindSource = kind == EmailStoreSpecialFolderKind.Unknown ? EmailStoreFolderClassificationSource.None : source;
    }

    private static string DirectoryOf(string path) {
        int slash = path.LastIndexOf('/');
        return slash < 0 ? string.Empty : path.Substring(0, slash);
    }

    private static string NameOf(string path) => path.Substring(path.LastIndexOf('/') + 1);

    private static EmailStoreSpecialFolderKind SystemKind(long? id) => id switch {
        2 => EmailStoreSpecialFolderKind.Inbox,
        3 => EmailStoreSpecialFolderKind.DeletedItems,
        4 => EmailStoreSpecialFolderKind.JunkEmail,
        5 => EmailStoreSpecialFolderKind.SentItems,
        6 => EmailStoreSpecialFolderKind.Drafts,
        7 => EmailStoreSpecialFolderKind.Contacts,
        10 => EmailStoreSpecialFolderKind.Calendar,
        15 => EmailStoreSpecialFolderKind.Tasks,
        _ => EmailStoreSpecialFolderKind.Unknown
    };

    private static EmailStoreSpecialFolderKind SystemKind(string name) => name switch {
        "Inbox" => EmailStoreSpecialFolderKind.Inbox,
        "Trash" => EmailStoreSpecialFolderKind.DeletedItems,
        "Junk" => EmailStoreSpecialFolderKind.JunkEmail,
        "Sent" => EmailStoreSpecialFolderKind.SentItems,
        "Drafts" => EmailStoreSpecialFolderKind.Drafts,
        "Contacts" => EmailStoreSpecialFolderKind.Contacts,
        "Calendar" => EmailStoreSpecialFolderKind.Calendar,
        "Tasks" => EmailStoreSpecialFolderKind.Tasks,
        _ => EmailStoreSpecialFolderKind.Unknown
    };

    private static string? ContainerClass(long? view) => view switch {
        ZimbraItemType.Message => "IPF.Note",
        ZimbraItemType.Contact => "IPF.Contact",
        ZimbraItemType.Appointment => "IPF.Appointment",
        ZimbraItemType.Task => "IPF.Task",
        _ => null
    };
}
