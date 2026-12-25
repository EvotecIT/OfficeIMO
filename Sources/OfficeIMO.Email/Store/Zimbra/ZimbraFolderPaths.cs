using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Chooses the archive directory of each source folder and the file form of each item for a Zimbra import.</summary>
internal sealed class ZimbraFolderPaths {
    private const int MaxNameLength = 120;
    private const string Forbidden = "/\\:\"*?<>|";
    private readonly Dictionary<string, EmailStoreFolderInfo> _folders;
    private readonly Dictionary<string, string> _paths = new Dictionary<string, string>(StringComparer.Ordinal);
    // Zimbra compares folder names without case.
    private readonly HashSet<string> _used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _unclaimed = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _copies = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _containers = new HashSet<string>(StringComparer.Ordinal);

    internal ZimbraFolderPaths(IReadOnlyList<EmailStoreFolderInfo> folders) {
        _folders = folders.ToDictionary(static folder => folder.Id.Value, StringComparer.Ordinal);
        // The well-known folders exist in every mailbox under fixed names, so mail lands in them whatever the source called
        // them. The names stay reserved even when the source has no such folder, so an ordinary folder cannot become one.
        foreach (EmailStoreSpecialFolderKind kind in SystemKinds) {
            _unclaimed.Add(SystemName(kind)!);
            _used.Add(SystemName(kind)!);
        }
        foreach (EmailStoreFolderInfo folder in folders) {
            if (folder.SpecialFolderKind is EmailStoreSpecialFolderKind.Root or EmailStoreSpecialFolderKind.IpmSubtree &&
                (folder.ItemCount ?? 0) == 0) _containers.Add(folder.Id.Value);
        }
        ClaimSystemNames(folders.Where(static folder => folder.ClassificationSource != EmailStoreFolderClassificationSource.DisplayName));
        // A name alone says little: "Archive/Inbox" is not the Inbox, so only top-level folders qualify by name.
        ClaimSystemNames(folders.Where(folder => folder.ClassificationSource == EmailStoreFolderClassificationSource.DisplayName &&
            (folder.ParentId is not { } parent || _containers.Contains(parent.Value))));
    }

    private void ClaimSystemNames(IEnumerable<EmailStoreFolderInfo> folders) {
        foreach (EmailStoreFolderInfo folder in folders) {
            string? name = folder.IsSearchFolder ? null : SystemName(folder.SpecialFolderKind);
            if (name != null && _unclaimed.Remove(name)) _paths[folder.Id.Value] = name;
        }
    }

    /// <summary>Path inside the archive, or an empty text for the unnamed top of a store.</summary>
    internal string GetPath(EmailStoreFolderInfo folder) {
        var chain = new Stack<EmailStoreFolderInfo>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string path = string.Empty;
        for (EmailStoreFolderInfo? current = folder; current != null && visited.Add(current.Id.Value);) {
            if (_containers.Contains(current.Id.Value)) break;
            if (_paths.TryGetValue(current.Id.Value, out string? known)) { path = known; break; }
            chain.Push(current);
            current = current.ParentId is { } parent && _folders.TryGetValue(parent.Value, out EmailStoreFolderInfo? next) ? next : null;
        }
        while (chain.Count > 0) {
            EmailStoreFolderInfo item = chain.Pop();
            string name = CleanName(item.Name);
            string candidate = path.Length == 0 ? name : string.Concat(path, "/", name);
            string unique = candidate;
            while (!_used.Add(unique)) {
                // Counting on from the last copy keeps many folders of one name linear.
                _copies.TryGetValue(candidate, out int copy);
                _copies[candidate] = copy = Math.Max(copy, 1) + 1;
                unique = string.Concat(candidate, "-", copy.ToString(CultureInfo.InvariantCulture));
            }
            path = _paths[item.Id.Value] = unique;
        }
        return path;
    }

    /// <summary>File form of an item, or null when Zimbra has none. A meeting request in a mail folder stays a message.</summary>
    internal static string? GetExtension(EmailDocument document, EmailStoreFolderInfo folder) {
        string messageClass = document.MessageClass ?? string.Empty;
        bool isMail = document.Format == EmailFileFormat.Eml || messageClass.StartsWith("IPM.Schedule", StringComparison.OrdinalIgnoreCase) ||
            messageClass.StartsWith("IPM.TaskRequest", StringComparison.OrdinalIgnoreCase);
        string? view = GetView(folder);
        switch (document.OutlookItemKind) {
            case OutlookItemKind.Appointment:
            case OutlookItemKind.Task:
                return isMail && view != ".ics" ? ".eml" : ".ics";
            case OutlookItemKind.Contact:
                return isMail && view != ".vcf" ? ".eml" : ".vcf";
            case OutlookItemKind.DistributionList:
            case OutlookItemKind.Journal:
            case OutlookItemKind.Note:
                return null;
            default:
                return ".eml";
        }
    }

    /// <summary>The file form a folder was made for, when the source says so.</summary>
    internal static string? GetView(EmailStoreFolderInfo folder) => folder.SpecialFolderKind switch {
        EmailStoreSpecialFolderKind.Calendar or EmailStoreSpecialFolderKind.Tasks => ".ics",
        EmailStoreSpecialFolderKind.Contacts => ".vcf",
        EmailStoreSpecialFolderKind.Inbox or EmailStoreSpecialFolderKind.SentItems or EmailStoreSpecialFolderKind.DeletedItems or
            EmailStoreSpecialFolderKind.Drafts or EmailStoreSpecialFolderKind.JunkEmail => ".eml",
        _ => folder.ContainerClass switch {
            "IPF.Appointment" or "IPF.Task" => ".ics",
            "IPF.Contact" => ".vcf",
            "IPF.Note" => ".eml",
            _ => null
        }
    };

    private static readonly EmailStoreSpecialFolderKind[] SystemKinds = {
        EmailStoreSpecialFolderKind.Inbox, EmailStoreSpecialFolderKind.SentItems, EmailStoreSpecialFolderKind.DeletedItems,
        EmailStoreSpecialFolderKind.Drafts, EmailStoreSpecialFolderKind.JunkEmail, EmailStoreSpecialFolderKind.Contacts,
        EmailStoreSpecialFolderKind.Calendar, EmailStoreSpecialFolderKind.Tasks
    };

    private static string? SystemName(EmailStoreSpecialFolderKind kind) => kind switch {
        EmailStoreSpecialFolderKind.Inbox => "Inbox",
        EmailStoreSpecialFolderKind.SentItems => "Sent",
        EmailStoreSpecialFolderKind.DeletedItems => "Trash",
        EmailStoreSpecialFolderKind.Drafts => "Drafts",
        EmailStoreSpecialFolderKind.JunkEmail => "Junk",
        EmailStoreSpecialFolderKind.Contacts => "Contacts",
        EmailStoreSpecialFolderKind.Calendar => "Calendar",
        EmailStoreSpecialFolderKind.Tasks => "Tasks",
        _ => null
    };

    private static string CleanName(string value) {
        var builder = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (builder.Length >= MaxNameLength) break;
            builder.Append(char.IsControl(character) || Forbidden.IndexOf(character) >= 0 ? '_' : character);
        }
        if (builder.Length > 0 && char.IsHighSurrogate(builder[builder.Length - 1])) builder.Length--;
        string name = builder.ToString().Trim().TrimEnd('.', ' ');
        // "Name!1" means a continuation of "Name" to Zimbra.
        int mark = name.LastIndexOf('!');
        if (mark >= 0 && mark < name.Length - 1 && name.Skip(mark + 1).All(static character => character is >= '0' and <= '9')) {
            name = string.Concat(name.Substring(0, mark), "_", name.Substring(mark + 1));
        }
        return name.Length == 0 ? "folder" : name;
    }
}
