using System.Globalization;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend {
    private readonly HashSet<string> _catalogFolderPaths = new HashSet<string>(StringComparer.Ordinal);

    // Mail in formats that a directory store does not read. They need another reader, so they are reported and never left out silently.
    private static readonly HashSet<string> OtherMailExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        ".tnef", ".pst", ".ost", ".olm", ".mbox", ".mbx", ".dbx", ".nsf"
    };

    private void Index(CancellationToken cancellationToken) {
        var unread = new UnreadFiles();
        List<MailboxCandidate> candidates = ScanCatalog(cancellationToken, true, out HashSet<string> folders, unread);
        _catalogFolderPaths.UnionWith(folders);
        ReadFolderManifest(folders, candidates, cancellationToken);
        Dictionary<string, MaildirManifestState> manifest = ReadMaildirManifest(candidates, cancellationToken);
        var maildirs = new Dictionary<string, bool>(StringComparer.Ordinal);
        var folderCounts = folders.ToDictionary(path => path, _ => 0, StringComparer.Ordinal);
        foreach (MailboxCandidate candidate in candidates.OrderBy(item => item.RelativePath, StringComparer.Ordinal)) {
            cancellationToken.ThrowIfCancellationRequested();
            _sourceLength = AddBounded(_sourceLength, new FileInfo(candidate.Path).Length);
            string folderId = GetFolderId(candidate.FolderPath);
            string id = string.Concat("directory:item:", candidate.RelativePath);
            bool listed = manifest.TryGetValue(candidate.RelativePath, out MaildirManifestState state);
            var file = new MailboxFile(id, folderId, candidate.Path, candidate.RelativePath,
                candidate.IsEmlx, candidate.MaildirFlags ?? (listed ? state.Flags : null));
            if (!candidate.IsEmlx && !candidate.IsAggregate && !candidate.IsAttachmentStorage) {
                if (listed && state.HasReceivedTime) {
                    file.ReceivedTime = new MaildirReceivedTime(state.ReceivedAt, isExact: true);
                } else if (IsMaildirFile(candidate.Path, maildirs)) {
                    file.UsesFileTime = true;
                    file.ReceivedTime = ReadMaildirFileTime(candidate.Path);
                }
            }
            _files.Add(file);
            if (candidate.IsAttachmentStorage) {
                string directory = Path.GetDirectoryName(candidate.Path)!;
                if (!_partialFiles.TryGetValue(directory, out List<MailboxFile>? parts)) {
                    parts = new List<MailboxFile>();
                    _partialFiles.Add(directory, parts);
                }
                parts.Add(file);
                continue;
            }
            int previousItemCount = _items.Count;
            if (candidate.IsAggregate) {
                var backend = new MboxStoreSessionBackend(() => OpenRegularMailboxFile(candidate.Path),
                    candidate.RelativePath, _options, cancellationToken, _resources);
                foreach (EmailStoreItemReference inner in backend.EnumerateItems(new EmailStoreEnumerationOptions(), cancellationToken)) {
                    string itemId = string.Concat(id, ":", inner.Id.Value);
                    AddItem(new EmailStoreItemReference(itemId, folderId, false, false), cancellationToken);
                    _aggregateItems.Add(itemId, new AggregateItem(backend, inner, folderId, candidate.RelativePath));
                }
                foreach (EmailDiagnostic diagnostic in backend.Diagnostics) AddDiagnostic(diagnostic, candidate.RelativePath);
            } else {
                _filesById.Add(id, file);
                AddItem(new EmailStoreItemReference(id, folderId, false, false), cancellationToken);
            }
            folderCounts.TryGetValue(candidate.FolderPath, out int previous);
            folderCounts[candidate.FolderPath] = previous + _items.Count - previousItemCount;
        }
        foreach (string path in folderCounts.Keys.OrderBy(item => item, StringComparer.Ordinal)) EnsureFolder(path, folderCounts);
        ReportUnreadFiles(unread, isMailbox: candidates.Count > 0 || folders.Count > 0);
    }

    private void ReportUnreadFiles(UnreadFiles unread, bool isMailbox) {
        const string readable = "A directory store reads EML, MIME, MSG, OFT, EMLX and Maildir messages.";
        if (unread.MailFiles.Count > 0) {
            string formats = string.Join(", ", unread.MailFiles
                .Select(entry => string.Concat(entry.Value.ToString(CultureInfo.InvariantCulture), " ", entry.Key)));
            AddDiagnostic(EmailDiagnostic.CatalogOmission("EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ",
                string.Concat("The directory has mail files that were left out: ", formats, ". ", readable,
                    " Open each of the other files on its own."), unread.FirstMailFile));
        } else if (unread.OtherFiles > 0 && !isMailbox) {
            AddDiagnostic(EmailDiagnostic.CatalogOmission("EMAIL_STORE_DIRECTORY_NO_MESSAGES",
                string.Concat("No file in the directory could be read as a message, so the store is empty. Files: ",
                    unread.OtherFiles.ToString(CultureInfo.InvariantCulture), ". ", readable)));
        }
    }

    private void AddItem(EmailStoreItemReference item, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_items.Count >= _options.MaxItems) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItems),
                _items.Count + 1L, _options.MaxItems);
        }
        _items.Add(item);
    }

    private List<MailboxCandidate> ScanCatalog(CancellationToken cancellationToken, bool recordDiagnostics,
        out HashSet<string> folders, UnreadFiles? unread = null) {
        var candidates = new List<MailboxCandidate>();
        long aggregateLength = 0;
        long entryCount = 0;
        folders = new HashSet<string>(StringComparer.Ordinal);
        var pending = new Stack<DirectoryCandidate>();
        string root = TrimTrailingDirectorySeparators(_root);
        if (root.EndsWith(".mbox", StringComparison.OrdinalIgnoreCase)) folders.Add(".");
        pending.Push(new DirectoryCandidate(root, 0));
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            DirectoryCandidate current = pending.Pop();
            try {
                // Enumerate lazily: the candidate bound is checked before a whole directory is allocated or sorted.
                foreach (FileSystemInfo entry in new DirectoryInfo(current.Path).EnumerateFileSystemInfos()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (++entryCount > _options.MaxDirectoryEntries) {
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDirectoryEntries),
                            entryCount, _options.MaxDirectoryEntries);
                    }
                    if ((entry.Attributes & FileAttributes.ReparsePoint) != 0) {
                        if (recordDiagnostics) AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_DIRECTORY_REPARSE_POINT_SKIPPED",
                            "A symbolic link or reparse point was skipped to keep traversal inside the mailbox root.",
                            OfficeDiagnosticSeverity.Information, ToRelativePath(entry.FullName)));
                        if (entry is FileInfo) unread?.AddLink();
                        continue;
                    }
                    if (entry.Name.StartsWith("._", StringComparison.Ordinal)) {
                        if (recordDiagnostics) AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_DIRECTORY_APPLEDOUBLE_SKIPPED",
                            "An AppleDouble filesystem sidecar was skipped.", OfficeDiagnosticSeverity.Information,
                            ToRelativePath(entry.FullName)));
                        continue;
                    }
                    if (entry is DirectoryInfo directory) {
                        if (current.Depth >= _options.MaxDirectoryDepth) {
                            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDirectoryDepth),
                                current.Depth + 1L, _options.MaxDirectoryDepth);
                        }
                        // An empty Maildir folder is still a folder: cur next to new marks it even without messages.
                        bool maildirFolder = string.Equals(directory.Name, "cur", StringComparison.OrdinalIgnoreCase) &&
                            Directory.Exists(Path.Combine(current.Path, "new"));
                        if (!current.IsAttachmentStorage &&
                            (directory.Name.EndsWith(".mbox", StringComparison.OrdinalIgnoreCase) || maildirFolder)) {
                            folders.Add(GetLogicalFolderPath(ToRelativePath(directory.FullName)));
                            if (folders.Count > _options.MaxFolders) {
                                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolders),
                                    folders.Count, _options.MaxFolders);
                            }
                        }
                        bool attachmentStorage = current.IsAttachmentStorage ||
                            directory.Name == "Attachments" && Directory.Exists(Path.Combine(current.Path, "Messages"));
                        pending.Push(new DirectoryCandidate(directory.FullName, current.Depth + 1, attachmentStorage));
                        continue;
                    }
                    if (!(entry is FileInfo file)) continue;
                    if (!current.IsAttachmentStorage && !IsMailboxFile(file)) {
                        unread?.Add(file, ToRelativePath(file.FullName));
                        continue;
                    }
                    if (!IsRegularMailboxFile(file.FullName)) {
                        if (recordDiagnostics) AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_DIRECTORY_SPECIAL_FILE_SKIPPED",
                            "A non-regular mailbox candidate was skipped without opening it as a blocking stream.",
                            OfficeDiagnosticSeverity.Warning, ToRelativePath(file.FullName)));
                        continue;
                    }
                    if (candidates.Count >= _options.MaxDirectoryFiles) {
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDirectoryFiles),
                            candidates.Count + 1L, _options.MaxDirectoryFiles);
                    }
                    aggregateLength = AddBounded(aggregateLength, file.Length);
                    candidates.Add(new MailboxCandidate(file.FullName, ToRelativePath(file.FullName),
                        IsEmlx(file), GetLogicalFolderPath(ToRelativePath(file.DirectoryName ?? _root)),
                        ParseMaildirFlags(file.Name, file.Directory?.Name), IsAggregateMailbox(file), current.IsAttachmentStorage));
                }
            } catch (Exception exception) when (!(exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore }) &&
                (exception is IOException || exception is UnauthorizedAccessException)) {
                if (!recordDiagnostics) throw new InvalidDataException("The mailbox-directory catalog is no longer readable.", exception);
                AddDiagnostic(EmailDiagnostic.CatalogOmission(
                    "EMAIL_STORE_DIRECTORY_ENUMERATION_FAILED", exception.Message, ToRelativePath(current.Path)));
            }
        }
        return candidates;
    }

    private void ValidateCatalog(CancellationToken cancellationToken) {
        if (_dbxCatalogPath != null) {
            ValidateDbxCatalog(cancellationToken);
            return;
        }
        List<MailboxCandidate> current = ScanCatalog(cancellationToken, false, out HashSet<string> folders);
        if (!folders.SetEquals(_catalogFolderPaths) || current.Count != _files.Count ||
            !new HashSet<string>(current.Select(file => file.RelativePath), StringComparer.Ordinal)
                .SetEquals(_files.Select(file => file.RelativePath))) {
            throw new InvalidDataException("The mailbox-directory catalog changed after it was indexed; reopen the session.");
        }
    }

    private void EnsureFolder(string path, IReadOnlyDictionary<string, int> counts) {
        if (_foldersById.ContainsKey(GetFolderId(path))) return;
        string? parentPath = GetParentPath(path);
        if (parentPath == null && path != "." && _catalogFolderPaths.Contains(".")) parentPath = ".";
        if (parentPath != null) EnsureFolder(parentPath, counts);
        if (_folders.Count >= _options.MaxFolders) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolders),
                _folders.Count + 1L, _options.MaxFolders);
        }
        string id = GetFolderId(path);
        string? parentId = parentPath == null ? null : GetFolderId(parentPath);
        string name = path == "." ? (DisplayName ?? "Mailbox") : GetLastPart(path);
        int count = counts.TryGetValue(path, out int directCount) ? directCount : 0;
        EmailStoreFolderInfo folder = _folderManifest.TryGetValue(path, out FolderManifestEntry original)
            ? new EmailStoreFolderInfo(id, parentId, original.Name, count, 0, original.Role, original.RoleSource)
            : new EmailStoreFolderInfo(id, parentId, name, count, 0);
        _folders.Add(folder);
        _foldersById.Add(id, folder);
    }

    private HashSet<string>? ResolveFolderIds(EmailStoreEnumerationOptions options) {
        if (options.FolderId?.Value is not { } requested) return null;
        if (!_foldersById.ContainsKey(requested)) {
            throw new KeyNotFoundException(
                "The requested folder does not belong to this mailbox-directory session.");
        }
        var result = new HashSet<string>(StringComparer.Ordinal) { requested };
        if (!options.IncludeDescendants) return result;
        bool added;
        do {
            added = false;
            foreach (EmailStoreFolderInfo folder in _folders) {
                if (folder.ParentId is { } parentId && result.Contains(parentId.Value) && result.Add(folder.Id.Value)) {
                    added = true;
                }
            }
        } while (added);
        return result;
    }

    private bool IsMailboxFile(FileInfo file) {
        if (IsAggregateMailbox(file)) return true;
        string extension = file.Extension;
        if (extension.Equals(".emlx", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".eml", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".mime", StringComparison.OrdinalIgnoreCase) ||
            IsOutlookExtension(extension)) return true;
        string? parent = file.Directory?.Name;
        return string.Equals(parent, "cur", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(parent, "new", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsOutlookExtension(string extension) =>
        extension.Equals(".msg", StringComparison.OrdinalIgnoreCase) ||
        extension.Equals(".oft", StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether the name says that the file is an Outlook item. The names in a Maildir say nothing about the content.</summary>
    private static bool HasOutlookName(string path) {
        string? parent = Path.GetFileName(Path.GetDirectoryName(path));
        return IsOutlookExtension(Path.GetExtension(path)) &&
            !string.Equals(parent, "cur", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(parent, "new", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsAggregateMailbox(FileInfo file) =>
        string.Equals(file.Name, "mbox", StringComparison.OrdinalIgnoreCase) &&
        file.Directory?.Name.EndsWith(".mbox", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>Counts the files of the directory that are not read as messages.</summary>
    private sealed class UnreadFiles {
        internal SortedDictionary<string, int> MailFiles { get; } = new SortedDictionary<string, int>(StringComparer.Ordinal);
        internal string? FirstMailFile { get; private set; }
        internal int OtherFiles { get; private set; }

        internal void AddLink() => OtherFiles++;

        internal void Add(FileInfo file, string relativePath) {
            // Outlook sends TNEF under this name. Any other .dat file can be anything.
            bool isWinmail = file.Name.Equals("winmail.dat", StringComparison.OrdinalIgnoreCase);
            if (isWinmail || OtherMailExtensions.Contains(file.Extension)) {
                string kind = (isWinmail ? file.Name : file.Extension).ToLowerInvariant();
                MailFiles.TryGetValue(kind, out int count);
                MailFiles[kind] = count + 1;
                // The file system decides the order of the files, so the first name keeps the report the same everywhere.
                if (FirstMailFile == null || string.CompareOrdinal(relativePath, FirstMailFile) < 0) FirstMailFile = relativePath;
            } else if (file.Name[0] != '.' && relativePath != ExportManifestName && relativePath != FolderManifestName) {
                OtherFiles++;
            }
        }
    }
}
