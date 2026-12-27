namespace OfficeIMO.Email.Store;

/// <summary>Reads the Notes folders of a database and decides in which one each message is listed.</summary>
/// <remarks>
/// A folder is a design note with a list of note identifiers. A message can be in any number of folders, while the store
/// lists it once, so that an export has it once: in the trash or the junk folder, in the first folder of the user, or in
/// the inbox, in this order. Calendar entries, contacts and tasks have a folder for each kind. All its folders stay available as names. Sent mail and drafts are in no folder. Notes finds
/// them with views, whose conditions <see cref="ComputeRole"/> applies.
/// </remarks>
internal sealed class NsfFolderIndex {
    private const string FolderIdPrefix = "nsf:folder:";
    private const int ViewListLength = 64 * 1024;
    private const int FolderTableObject = 10;
    private const int ObjectTypeMask = 0x1FFF;
    private const int TableHeaderLength = 18;
    private const int TableSignature = 4;
    private const int TableRunLength = 5;
    private const int IdentifierStep = 4;
    private const long MaximumEntries = 10_000_000;
    private const int MaximumReportedNames = 5;

    // Notes keeps these names in every language, some of them as an alias of a translated title.
    private static readonly Dictionary<string, EmailStoreSpecialFolderKind> SystemNames =
        new Dictionary<string, EmailStoreSpecialFolderKind>(StringComparer.OrdinalIgnoreCase) {
            ["($Inbox)"] = EmailStoreSpecialFolderKind.Inbox,
            ["($Drafts)"] = EmailStoreSpecialFolderKind.Drafts,
            ["IMAPDrafts"] = EmailStoreSpecialFolderKind.Drafts,
            ["($Sent)"] = EmailStoreSpecialFolderKind.SentItems,
            ["IMAPSent"] = EmailStoreSpecialFolderKind.SentItems,
            ["($JunkMail)"] = EmailStoreSpecialFolderKind.JunkEmail,
            ["($Trash)"] = EmailStoreSpecialFolderKind.DeletedItems
        };
    private static readonly (EmailStoreSpecialFolderKind Kind, string Id, string Name)[] SystemFolders = {
        (EmailStoreSpecialFolderKind.Inbox, "inbox", "Inbox"),
        (EmailStoreSpecialFolderKind.Drafts, "drafts", "Drafts"),
        (EmailStoreSpecialFolderKind.SentItems, "sent", "Sent"),
        (EmailStoreSpecialFolderKind.JunkEmail, "junk", "Junk"),
        (EmailStoreSpecialFolderKind.DeletedItems, "trash", "Trash"),
        (EmailStoreSpecialFolderKind.Calendar, "calendar", "Calendar"),
        (EmailStoreSpecialFolderKind.Contacts, "contacts", "Contacts"),
        (EmailStoreSpecialFolderKind.Tasks, "tasks", "Tasks")
    };

    private readonly NsfDatabase _database;
    private readonly EmailStoreReaderOptions _options;
    private readonly List<Folder> _folders = new List<Folder>();
    private readonly List<Node> _nodes = new List<Node>();
    private readonly Dictionary<EmailStoreSpecialFolderKind, Node> _systemNodes = new Dictionary<EmailStoreSpecialFolderKind, Node>();
    // System folders that exist in the database, as a folder or as a view.
    private readonly HashSet<EmailStoreSpecialFolderKind> _systemKinds = new HashSet<EmailStoreSpecialFolderKind>();
    private readonly Dictionary<uint, List<Folder>> _memberships = new Dictionary<uint, List<Folder>>();
    private readonly Dictionary<uint, Node> _locations = new Dictionary<uint, Node>();
    private readonly List<string> _unreadable = new List<string>();
    private long _unreadableCount;
    private long _entries;

    internal NsfFolderIndex(NsfDatabase database, EmailStoreReaderOptions options) {
        _database = database;
        _options = options;
    }

    /// <summary>Adds the folder or view that a design note describes.</summary>
    internal void AddDesign(NsfNote note, CancellationToken cancellationToken) {
        string title;
        string flags;
        uint? table = null;
        bool isUnused = false;
        try {
            note.LoadItems(cancellationToken);
            var fields = new NsfFields(note, ViewListLength, cancellationToken);
            flags = fields.Text("$Flags") ?? string.Empty;
            title = fields.Text("$TITLE") ?? string.Empty;
            if (flags.IndexOf('F') >= 0) {
                table = ReadTableIdentifier(new NsfFields(note, ViewListLength, cancellationToken));
                // Notes adds the list and the view index when a folder is used for the first time.
                isUnused = !note.Items.Any(item => item.Is("$FolderIDTable") || item.Is("$FolderObject") || item.Is("$Collection"));
            }
            if (fields.HasDamagedValues) throw NsfSource.Invalid("A folder is damaged.");
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            ReportUnreadable("a folder or view without a readable name");
            return;
        }

        // The title has the name first, followed by its aliases.
        string[] names = title.Split('|').Select(name => name.Trim()).ToArray();
        EmailStoreSpecialFolderKind kind = EmailStoreSpecialFolderKind.Unknown;
        foreach (string name in names) if (SystemNames.TryGetValue(name, out kind)) break;
        bool isFolder = flags.IndexOf('F') >= 0;
        if (isFolder || kind is EmailStoreSpecialFolderKind.SentItems or EmailStoreSpecialFolderKind.Drafts) {
            if (kind != EmailStoreSpecialFolderKind.Unknown) _systemKinds.Add(kind);
        }
        if (!isFolder) return;
        if (_folders.Count >= _options.MaxFolders) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolders), _folders.Count + 1L, _options.MaxFolders);
        }
        string[] path = SplitPath(names[0]);
        if (path.Length == 0) path = new[] { "Folder " + FormatIdentifier(note.Identifier) };
        _folders.Add(new Folder(note.Identifier, path, kind, table, isUnused));
    }

    /// <summary>Returns the view that shows a message which is in no folder, by the conditions of the Notes mail design.</summary>
    internal static EmailStoreSpecialFolderKind ComputeRole(NsfNote note, NsfNoteKind kind, CancellationToken cancellationToken) {
        if (kind == NsfNoteKind.Appointment) return EmailStoreSpecialFolderKind.Calendar;
        if (kind == NsfNoteKind.Task) return EmailStoreSpecialFolderKind.Tasks;
        if (kind is NsfNoteKind.Contact or NsfNoteKind.Group) return EmailStoreSpecialFolderKind.Contacts;
        List<string> excluded;
        try {
            excluded = new NsfFields(note, ViewListLength, cancellationToken).Texts("ExcludeFromView");
        } catch (OfficeLimitExceededException) {
            return EmailStoreSpecialFolderKind.Unknown;
        }
        bool IsExcluded(string view) => excluded.Contains(view, StringComparer.OrdinalIgnoreCase);
        if (HasValue(note, "PostedDate")) {
            return HasValue(note, "DeliveredDate") || IsExcluded("S")
                ? EmailStoreSpecialFolderKind.Unknown : EmailStoreSpecialFolderKind.SentItems;
        }
        return HasValue(note, "DeliveredDate") || HasValue(note, "$MessageType") || note.Items.Any(item => item.Is("ISMAILSTATIONERY")) ||
            IsExcluded("D") || IsExcluded("A") ? EmailStoreSpecialFolderKind.Unknown : EmailStoreSpecialFolderKind.Drafts;
    }

    /// <summary>Reads the lists of all folders and gives every message its place.</summary>
    /// <param name="messages">Messages and the view that shows each of them when it is in no folder.</param>
    /// <param name="itemOf">Finds the message or entry that a note belongs to.</param>
    /// <param name="displayName">Name of the folder for messages that have no other place.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    internal IReadOnlyList<EmailStoreFolderInfo> Build(IReadOnlyDictionary<uint, EmailStoreSpecialFolderKind> messages,
        Func<uint, uint> itemOf, string displayName, CancellationToken cancellationToken) {
        // The folder that takes an entry is one of its first note, and the other notes only add their folders.
        var first = new Dictionary<uint, Folder>();
        _folders.Sort(CompareFolders);
        foreach (Folder folder in _folders) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                foreach (uint note in ReadTable(folder, cancellationToken)) {
                    uint identifier = itemOf(note);
                    // The list keeps the identifiers of documents that were deleted since.
                    if (!messages.ContainsKey(identifier)) continue;
                    if (!_memberships.TryGetValue(identifier, out List<Folder>? folders))
                        _memberships.Add(identifier, folders = new List<Folder>(1));
                    if (folders.Count == 0 || folders[folders.Count - 1] != folder) folders.Add(folder);
                    if (note == identifier && !first.ContainsKey(note)) first.Add(note, folder);
                }
            } catch (InvalidDataException) {
                ReportUnreadable(folder.Name);
            }
        }

        _systemKinds.UnionWith(messages.Values.Where(HasOwnFolder));
        foreach ((EmailStoreSpecialFolderKind kind, string id, string name) in SystemFolders)
            if (_systemKinds.Contains(kind)) _systemNodes.Add(kind, AddNode(id, null, name, kind));
        AddUserFolders();
        Node? remaining = null;
        foreach (KeyValuePair<uint, EmailStoreSpecialFolderKind> message in messages) {
            Node? node = null;
            // The folders are sorted by the order in which they take a message.
            first.TryGetValue(message.Key, out Folder? place);
            // Calendars, contacts and tasks have folders of their own, also when a mail folder has the item as well.
            bool hasOwnFolder = HasOwnFolder(message.Value) && place?.Kind != EmailStoreSpecialFolderKind.DeletedItems;
            if (place != null && !place.IsHidden && !hasOwnFolder) node = NodeOf(place);
            else if (!_systemNodes.TryGetValue(message.Value, out node) && place != null) node = NodeOf(place);
            node ??= remaining ??= AddNode("other", null, displayName, EmailStoreSpecialFolderKind.Unknown);
            node.ItemCount++;
            _locations.Add(message.Key, node);
        }
        if (_nodes.Count == 0) AddNode("other", null, displayName, EmailStoreSpecialFolderKind.Unknown);
        return _nodes.Select(node => new EmailStoreFolderInfo(node.Id, node.Parent?.Id, node.Name, node.ItemCount, 0, node.Kind,
            node.Kind == EmailStoreSpecialFolderKind.Unknown
                ? EmailStoreFolderClassificationSource.None : EmailStoreFolderClassificationSource.SourceIdentifier)).ToArray();
    }

    /// <summary>Folder in which a message is listed, or null when it is not a message of this database.</summary>
    internal string? FindFolderId(uint identifier) => _locations.TryGetValue(identifier, out Node? node) ? node.Id : null;

    /// <summary>Paths of all folders that contain a message, beginning with the one that lists it when that is a folder.</summary>
    internal string[] FolderPaths(uint identifier) => _memberships.TryGetValue(identifier, out List<Folder>? folders)
        ? folders.Select(folder => folder.Name).Distinct(StringComparer.Ordinal).ToArray() : Array.Empty<string>();

    internal void Report(Action<EmailDiagnostic> report) {
        if (_unreadableCount > 0) {
            string names = string.Join(", ", _unreadable) + (_unreadableCount > _unreadable.Count ? " and others" : string.Empty);
            report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_FOLDER_UNREADABLE",
                "The contents of " + _unreadableCount.ToString(CultureInfo.InvariantCulture) + " Notes folders cannot be read: " + names +
                ". Their messages are listed in other folders.", OfficeDiagnosticSeverity.Warning, "nsf:folders",
                OfficeConversionLossKind.Omission, operation: "open-store"));
        }
        int several = _memberships.Values.Count(folders => folders.Count > 1);
        if (several > 0) {
            report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_SEVERAL_FOLDERS", several.ToString(CultureInfo.InvariantCulture) +
                " messages are in more than one Notes folder. Each is listed once; the property Nsf:Folders of the message has all its folders.",
                OfficeDiagnosticSeverity.Information, "nsf:folders"));
        }
    }

    private static bool HasOwnFolder(EmailStoreSpecialFolderKind kind) =>
        kind is EmailStoreSpecialFolderKind.Calendar or EmailStoreSpecialFolderKind.Contacts or EmailStoreSpecialFolderKind.Tasks;

    private static bool HasValue(NsfNote note, string name) => NsfCalendarIndex.HasValue(note, name);

    private static string[] SplitPath(string name) =>
        name.Split('\\').Select(part => part.Trim()).Where(part => part.Length > 0).ToArray();

    private static string FormatIdentifier(uint identifier) => identifier.ToString("x8", CultureInfo.InvariantCulture);

    private static int CompareFolders(Folder left, Folder right) {
        int result = left.Order.CompareTo(right.Order);
        for (int index = 0; result == 0 && index < Math.Min(left.Path.Length, right.Path.Length); index++) {
            result = StringComparer.OrdinalIgnoreCase.Compare(left.Path[index], right.Path[index]);
        }
        if (result == 0) result = left.Path.Length.CompareTo(right.Path.Length);
        return result != 0 ? result : left.Identifier.CompareTo(right.Identifier);
    }

    private static uint? ReadTableIdentifier(NsfFields fields) {
        NsfNote.NsfItemEntry[] items = fields.Named("$FolderIDTable").ToArray();
        NsfValue value;
        try {
            if (items.Length != 1 || !fields.TryRead(items[0], out value)) return null;
        } catch (OfficeLimitExceededException) {
            // The folder stays visible with its name, as for a missing list.
            return null;
        }
        if (value.Type != NsfItemType.Object || value.Length < 6 ||
            (EmailBinary.ReadUInt16(value.Bytes, value.Start) & ObjectTypeMask) != FolderTableObject) return null;
        return EmailBinary.ReadUInt32(value.Bytes, value.Start + 2);
    }

    /// <summary>Reads the identifiers in a folder. They are stored as runs of consecutive identifiers.</summary>
    private List<uint> ReadTable(Folder folder, CancellationToken cancellationToken) {
        if (folder.IsUnused) return new List<uint>();
        NsfRecord? record = folder.Table is { } identifier ? _database.OpenObject(identifier, out _, cancellationToken) : null;
        if (record == null) throw NsfSource.Invalid("The contents of a folder are missing.");
        byte[] header = record.Read(0, TableHeaderLength, cancellationToken);
        int count = EmailBinary.ReadUInt16(header, 4);
        int runs = EmailBinary.ReadUInt16(header, 6);
        if (EmailBinary.ReadUInt32(header, 0) != TableSignature) throw NsfSource.Invalid("The contents of a folder have an unknown format.");
        // Several folders of a damaged database can lead to the same list.
        _entries += count;
        if (_entries > MaximumEntries) throw NsfSource.Invalid("The folders have too many entries.");
        byte[] table = record.Read(TableHeaderLength, runs * TableRunLength, cancellationToken);
        var identifiers = new List<uint>(count);
        ulong next = 1;
        for (int run = 0; run < runs; run++) {
            int length = table[run * TableRunLength] + 1;
            uint first = EmailBinary.ReadUInt32(table, run * TableRunLength + 1);
            // The runs are sorted, and the header has the number of identifiers.
            if (first < next || length > count - identifiers.Count) throw NsfSource.Invalid("The contents of a folder are damaged.");
            for (int index = 0; index < length; index++) identifiers.Add(unchecked(first + (uint)(index * IdentifierStep)));
            next = first + (ulong)length * IdentifierStep;
        }
        if (identifiers.Count != count || next > uint.MaxValue) throw NsfSource.Invalid("The contents of a folder are damaged.");
        return identifiers;
    }

    private void AddUserFolders() {
        var byPath = new Dictionary<string, Node>(StringComparer.OrdinalIgnoreCase);
        foreach (Folder folder in _folders) {
            if (folder.IsHidden || folder.Kind != EmailStoreSpecialFolderKind.Unknown) continue;
            Node? parent = null;
            string path = string.Empty;
            // Levels beyond the limit stay together in the name of the last one.
            int levels = Math.Min(folder.Path.Length, _options.MaxDirectoryDepth);
            for (int level = 0; level < levels - 1; level++) {
                path = level == 0 ? folder.Path[0] : path + "\\" + folder.Path[level];
                if (!byPath.TryGetValue(path, out Node? node)) {
                    // Notes stores only the full name, so an upper level can exist without being a folder.
                    node = AddNode("/" + path, parent, folder.Path[level], EmailStoreSpecialFolderKind.Unknown);
                    byPath.Add(path, node);
                }
                parent = node;
            }
            string name = string.Join("\\", folder.Path.Skip(levels - 1));
            folder.Node = AddNode(FormatIdentifier(folder.Identifier), parent, name, EmailStoreSpecialFolderKind.Unknown);
            path = parent == null ? name : path + "\\" + name;
            if (!byPath.ContainsKey(path)) byPath.Add(path, folder.Node);
        }
    }

    private Node NodeOf(Folder folder) => folder.Node ??= folder.Kind != EmailStoreSpecialFolderKind.Unknown ? _systemNodes[folder.Kind]
        : AddNode(FormatIdentifier(folder.Identifier), null, folder.Name, EmailStoreSpecialFolderKind.Unknown);

    private Node AddNode(string id, Node? parent, string name, EmailStoreSpecialFolderKind kind) {
        if (_nodes.Count >= _options.MaxFolders) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolders), _nodes.Count + 1L, _options.MaxFolders);
        }
        var node = new Node(FolderIdPrefix + id, parent, name, kind);
        _nodes.Add(node);
        return node;
    }

    private void ReportUnreadable(string name) {
        _unreadableCount++;
        if (_unreadable.Count < MaximumReportedNames) _unreadable.Add(name);
    }

    /// <summary>A stored folder.</summary>
    private sealed class Folder {
        internal Folder(uint identifier, string[] path, EmailStoreSpecialFolderKind kind, uint? table, bool isUnused) {
            Identifier = identifier;
            Path = path;
            Kind = kind;
            Table = table;
            IsUnused = isUnused;
            string name = string.Join("\\", path);
            // Notes does not show folders whose name is in parentheses.
            IsHidden = kind == EmailStoreSpecialFolderKind.Unknown && name[0] == '(' && name[name.Length - 1] == ')';
            Name = SystemFolders.FirstOrDefault(system => system.Kind == kind).Name ?? name;
            Order = kind switch {
                EmailStoreSpecialFolderKind.DeletedItems => 0,
                EmailStoreSpecialFolderKind.JunkEmail => 1,
                EmailStoreSpecialFolderKind.Unknown => IsHidden ? 5 : 2,
                EmailStoreSpecialFolderKind.Inbox => 3,
                _ => 4
            };
        }
        internal uint Identifier { get; }
        internal string[] Path { get; }
        internal string Name { get; }
        internal EmailStoreSpecialFolderKind Kind { get; }
        internal bool IsHidden { get; }
        internal int Order { get; }
        /// <summary>Object with the contents, or null when the design note does not name one.</summary>
        internal uint? Table { get; }
        /// <summary>True when the design note has no stored contents at all.</summary>
        internal bool IsUnused { get; }
        internal Node? Node { get; set; }
    }

    /// <summary>A folder as the store shows it.</summary>
    private sealed class Node {
        internal Node(string id, Node? parent, string name, EmailStoreSpecialFolderKind kind) {
            Id = id;
            Parent = parent;
            Name = name;
            Kind = kind;
        }
        internal string Id { get; }
        internal Node? Parent { get; }
        internal string Name { get; }
        internal EmailStoreSpecialFolderKind Kind { get; }
        internal int ItemCount { get; set; }
    }
}
