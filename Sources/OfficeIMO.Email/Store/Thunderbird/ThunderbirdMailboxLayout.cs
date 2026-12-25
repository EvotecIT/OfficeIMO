namespace OfficeIMO.Email.Store;

/// <summary>Maps a source folder to its mailbox file relative to Thunderbird Local Folders.</summary>
internal sealed class ThunderbirdMailboxFolder {
    internal ThunderbirdMailboxFolder(EmailStoreFolderInfo info, string relativePath) {
        Info = info;
        RelativePath = relativePath;
    }

    internal EmailStoreFolderInfo Info { get; }
    internal string RelativePath { get; }
    internal int? DeclaredItemCount => Info.ItemCount is int count && count >= 0 ? count : null;
    internal bool IsRenamed => Path.GetFileName(RelativePath) != Info.Name;
}

internal static class ThunderbirdMailboxLayout {
    private const string ChildDirectorySuffix = ".sbd";
    // Longer folder names can be mapped to a different file during Thunderbird discovery.
    private const int ThunderbirdFolderNameLength = 55;
    private const int FolderNameByteLimit = EmailStoreExportPathBuilder.MaximumPortableComponentBytes -
        EmailStoreExportPathBuilder.AtomicTemporarySuffixBytes - 16;

    // Local Folders manages these names itself and does not discover them as mbox files.
    private static readonly HashSet<string> MetadataNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "feeditems.json", "feeditems.json.backup", "feeditems.json.corrupt", "feeditems.json.tmp", "feeditems.rdf",
        "feeds.json", "feeds.json.backup", "feeds.json.corrupt", "feeds.json.tmp", "feeds.rdf", "filterlog.html",
        "filters.js", "junklog.html", "mailfilt.log", "msgfilterrules.dat", "popstate.dat", "rules.dat",
        "rulesbackup.dat", "sort.dat"
    };

    private static readonly string[] MetadataSuffixes = { ".mozmsgs", ".msf", ChildDirectorySuffix, ".snm", ".toc" };

    /// <summary>
    /// Plans extensionless mailbox files and their sibling <c>.sbd</c> directories in source order.
    /// Search folders are omitted. Their ordinary descendants remain attached to the nearest exported ancestor.
    /// </summary>
    internal static IReadOnlyList<ThunderbirdMailboxFolder> Plan(IReadOnlyList<EmailStoreFolderInfo> folders) {
        ArgumentNullException.ThrowIfNull(folders);
        var catalog = new Dictionary<string, EmailStoreFolderInfo>(StringComparer.Ordinal);
        foreach (EmailStoreFolderInfo folder in folders) {
            if (catalog.ContainsKey(folder.Id.Value)) {
                throw new InvalidDataException("The mailbox folder catalog contains a duplicate folder identifier.");
            }
            catalog.Add(folder.Id.Value, folder);
        }

        var paths = new Dictionary<string, string>(StringComparer.Ordinal);
        var namesByDirectory = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        // Resolve name collisions by stable source identity even when a provider returns folders in a different order.
        foreach (EmailStoreFolderInfo folder in folders.OrderBy(static item => item.Id.Value, StringComparer.Ordinal)) {
            PlanPath(folder, catalog, paths, namesByDirectory);
        }

        var result = new List<ThunderbirdMailboxFolder>(folders.Count);
        foreach (EmailStoreFolderInfo folder in folders) {
            if (!folder.IsSearchFolder) result.Add(new ThunderbirdMailboxFolder(folder, paths[folder.Id.Value]));
        }
        return result.AsReadOnly();
    }

    private static void PlanPath(EmailStoreFolderInfo folder,
        IReadOnlyDictionary<string, EmailStoreFolderInfo> catalog, Dictionary<string, string> paths,
        Dictionary<string, HashSet<string>> namesByDirectory) {
        if (paths.ContainsKey(folder.Id.Value)) return;
        var chain = new Stack<EmailStoreFolderInfo>();
        var chainIds = new HashSet<string>(StringComparer.Ordinal);
        string parentPath;
        EmailStoreFolderInfo current = folder;
        while (true) {
            if (paths.TryGetValue(current.Id.Value, out string? plannedPath)) {
                parentPath = plannedPath;
                break;
            }
            if (!chainIds.Add(current.Id.Value)) {
                throw new InvalidDataException("The mailbox folder catalog contains a parent cycle.");
            }
            chain.Push(current);
            if (current.ParentId is not { } parentId) {
                parentPath = string.Empty;
                break;
            }
            if (!catalog.TryGetValue(parentId.Value, out EmailStoreFolderInfo? parent)) {
                throw new InvalidDataException("The mailbox folder catalog refers to a parent that is missing.");
            }
            current = parent;
        }

        while (chain.Count > 0) {
            EmailStoreFolderInfo next = chain.Pop();
            if (!next.IsSearchFolder) {
                string baseDirectory = parentPath.Length == 0 ? string.Empty : parentPath + ChildDirectorySuffix + "/";
                if (!namesByDirectory.TryGetValue(baseDirectory, out HashSet<string>? usedNames)) {
                    usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    namesByDirectory.Add(baseDirectory, usedNames);
                }
                string stem = GetMailboxName(next.Name);
                string name = stem;
                for (int ordinal = 2; !usedNames.Add(name.Normalize(NormalizationForm.FormC)); ordinal++) {
                    string suffix = "-" + ordinal.ToString(CultureInfo.InvariantCulture);
                    name = LimitName(stem, ThunderbirdFolderNameLength - suffix.Length) + suffix;
                }
                parentPath = baseDirectory + name;
            }
            paths.Add(next.Id.Value, parentPath);
        }
    }

    private static string GetMailboxName(string name) {
        string stem = EmailStoreExportPathBuilder.EscapeDeviceName(EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(
            name, ThunderbirdFolderNameLength, FolderNameByteLimit, "folder", EmailStoreSegmentCharacters.Spaced));
        if (MetadataNames.Contains(stem) || stem.StartsWith("feeditems_error", StringComparison.OrdinalIgnoreCase)) {
            stem = "_" + stem;
        }
        stem = LimitName(stem, ThunderbirdFolderNameLength);
        if (MetadataSuffixes.Any(suffix => stem.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))) {
            stem = LimitName(stem, ThunderbirdFolderNameLength - 1) + "_";
        }
        return stem;
    }

    private static string LimitName(string name, int maximumLength) =>
        name.Length <= maximumLength ? name
            // A pair of surrogates is one character and must not be cut in half.
            : name.Substring(0, char.IsHighSurrogate(name[maximumLength - 1]) ? maximumLength - 1 : maximumLength).TrimEnd(' ', '.');
}
