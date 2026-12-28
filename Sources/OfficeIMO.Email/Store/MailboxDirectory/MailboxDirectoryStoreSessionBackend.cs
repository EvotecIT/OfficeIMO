using OfficeIMO.Email;
using System.Runtime.InteropServices;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend : IEmailStoreBulkReadBackend, IEmailStoreOriginalMessageBackend {
    private readonly string _root;
    private readonly string _unixOpenRoot;
    private readonly string _windowsOpenRoot;
    private readonly StringComparison _rootComparison;
    private readonly EmailStoreReaderOptions _options;
    private readonly string? _dbxCatalogPath;
    private readonly EmailStoreReadResources _resources;
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
    private readonly List<EmailStoreFolderInfo> _folders = new List<EmailStoreFolderInfo>();
    private readonly List<MailboxFile> _files = new List<MailboxFile>();
    private readonly List<EmailStoreItemReference> _items = new List<EmailStoreItemReference>();
    private readonly HashSet<string> _diagnosticKeys = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<string, AggregateItem> _aggregateItems =
        new Dictionary<string, AggregateItem>(StringComparer.Ordinal);
    private readonly Dictionary<string, MailboxFile> _filesById =
        new Dictionary<string, MailboxFile>(StringComparer.Ordinal);
    private readonly Dictionary<string, List<MailboxFile>> _partialFiles;
    private readonly Dictionary<string, EmailStoreFolderInfo> _foldersById =
        new Dictionary<string, EmailStoreFolderInfo>(StringComparer.Ordinal);
    private long _sourceLength;

    internal MailboxDirectoryStoreSessionBackend(string path, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, string? dbxCatalogPath = null) {
        _root = AppendSeparator(Path.GetFullPath(path));
        _dbxCatalogPath = dbxCatalogPath;
        string rootWithoutSeparator = TrimTrailingDirectorySeparators(_root);
        string? rootParent = Path.GetDirectoryName(rootWithoutSeparator);
        _rootComparison = EmailStorePathIdentity.GetComparison(rootParent ?? rootWithoutSeparator);
        _partialFiles = new Dictionary<string, List<MailboxFile>>(EmailStorePathIdentity.GetComparer(rootParent ?? rootWithoutSeparator));
        _unixOpenRoot = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
            ? _root
            : AppendSeparator(ResolveUnixRealPath(rootWithoutSeparator) ?? rootWithoutSeparator);
        _windowsOpenRoot = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
            ? AppendSeparator(EmailStorePathIdentity.ResolvePhysicalPath(
                rootWithoutSeparator))
            : _root;
        _options = options;
        _resources = new EmailStoreReadResources(options);
        DisplayName = new DirectoryInfo(path).Name;
        if (dbxCatalogPath == null) {
            Index(cancellationToken);
        } else {
            try { IndexDbxCatalog(dbxCatalogPath, cancellationToken); }
            catch { _resources.Dispose(); throw; }
        }
    }

    public EmailStoreFormat Format => _dbxCatalogPath == null
        ? EmailStoreFormat.MailboxDirectory : EmailStoreFormat.Dbx;
    public string? DisplayName { get; }
    public long SourceLength => _sourceLength;
    public IReadOnlyList<EmailStoreFolderInfo> Folders => _folders;
    public IReadOnlyList<EmailDiagnostic> Diagnostics => _diagnostics;
    internal string RootPath => _root;

    public IEnumerable<EmailStoreItemReference> EnumerateItems(
        EmailStoreEnumerationOptions options, CancellationToken cancellationToken) {
        ValidateDbxCatalog(cancellationToken);
        HashSet<string>? folders = ResolveFolderIds(options);
        if (!options.IncludeRegularItems) yield break;
        int count = 0;
        foreach (EmailStoreItemReference item in _items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folders != null && !folders.Contains(item.FolderId.Value)) continue;
            if (++count > options.MaxItems) yield break;
            yield return item;
        }
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (TryGetAggregate(reference, out AggregateItem aggregate)) {
            ValidateDbxCatalog(cancellationToken);
            EmailStoreItemSummary summary = aggregate.Backend.ReadSummary(aggregate.Reference, cancellationToken);
            ValidateDbxCatalog(cancellationToken);
            return summary;
        }
        if (!_filesById.TryGetValue(reference.Id.Value, out MailboxFile? file) || file.FolderId != reference.FolderId.Value ||
            reference.IsAssociated || reference.IsOrphaned) throw new KeyNotFoundException("The item reference does not belong to this mailbox-directory session.");
        if (file.Summary != null) {
            using FileStream input = OpenRegularMailboxFile(file.Path);
            ValidateFileSource(file, input, cancellationToken);
            RefreshReceivedTime(file);
            if (file.Summary != null) return file.Summary;
        }
        file.Summary = EmailStoreItemSummary.FromItem(ReadItem(reference,
            new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.Metadata }, cancellationToken));
        return file.Summary;
    }

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        if (TryGetAggregate(reference, out AggregateItem aggregate)) {
            ValidateDbxCatalog(cancellationToken);
            JoinBulkRead(aggregate.Backend, cancellationToken);
            EmailStoreItem item = aggregate.Backend.ReadItem(aggregate.Reference, options, cancellationToken);
            ValidateDbxCatalog(cancellationToken);
            ApplyDirectoryProperties(item.Document, reference.Id.Value, reference.FolderId.Value, aggregate.RelativePath);
            foreach (EmailDiagnostic diagnostic in aggregate.Backend.Diagnostics) {
                AddDiagnostic(diagnostic, aggregate.RelativePath);
            }
            EmailStoreItemSummary summary = aggregate.Backend is DbxStoreSessionBackend
                ? EmailStoreItemSummary.FromItem(item)
                : aggregate.Backend.ReadSummary(aggregate.Reference, cancellationToken);
            return new EmailStoreItem(reference.Id.Value, reference.FolderId.Value, item.Document,
                loadedParts: item.LoadedParts, format: Format, summary: summary) { OriginalMessage = item.OriginalMessage };
        }
        if (!_filesById.TryGetValue(reference.Id.Value, out MailboxFile? file) ||
            file.FolderId != reference.FolderId.Value || reference.IsAssociated || reference.IsOrphaned) {
            throw new KeyNotFoundException(
                "The item reference does not belong to this mailbox-directory session.");
        }
        bool includeAttachmentContent = options.Includes(EmailStoreItemReadParts.AttachmentContent);
        bool includeEmbeddedMessages = options.Includes(EmailStoreItemReadParts.EmbeddedItems);
        using (FileStream stream = OpenRegularMailboxFile(file.Path)) {
            ValidateFileSource(file, stream, cancellationToken);
            EmailDocument document;
            byte[]? original;
            bool isOutlookItem = EmailDocumentReader.HasOutlookSignature(stream);
            if (file.IsEmlx && !isOutlookItem) {
                EmailStoreReadResult result = new EmlxStoreReader(_options, includeAttachmentContent, options.MaxDecodedPropertyBytes,
                    includeEmbeddedMessages, _resources, options.PreferStreamingAttachmentContent,
                    part => OpenPartialPart(file, part, cancellationToken), options.KeepsOriginal)
                    .Read(stream, Path.GetFileName(file.Path), cancellationToken);
                ValidateFileSource(file, stream, cancellationToken);
                foreach (EmailDiagnostic diagnostic in result.Diagnostics) AddDiagnostic(diagnostic, file.RelativePath);
                EmailStoreItem item = result.Store.Folders.SelectMany(folder => folder.Items).Single();
                document = item.Document;
                original = item.OriginalMessage;
            } else {
                using EmailReadResult result = EmailStoreMessageReader.Read(stream, _options, cancellationToken,
                    options.KeepsOriginal && !isOutlookItem, out original, includeAttachmentContent, options.MaxDecodedPropertyBytes, includeEmbeddedMessages, options.PreferStreamingAttachmentContent,
                    HasOutlookName(file.Path) ? file.Path : null);
                CopyDiagnostics(result.Diagnostics, file.RelativePath);
                document = result.Document;
                ValidateFileSource(file, stream, cancellationToken);
                // An Outlook file has no original message to fall back on, so an export would write an empty message for a damaged one.
                if ((isOutlookItem || HasOutlookName(file.Path)) && (document.Format is EmailFileFormat.Unknown or EmailFileFormat.Mbox ||
                    result.Diagnostics.Any(IsUnreadableItem))) {
                    throw new InvalidDataException(string.Concat("The Outlook item '", file.RelativePath, "' could not be read. ",
                        result.Diagnostics.LastOrDefault(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error)?.Message));
                }
                _resources.Adopt(result);
                // A message file has no other place for these flags. In a Maildir they belong to the file name.
                if (!isOutlookItem && !file.UsesFileTime && file.RelativePath.EndsWith(".eml", StringComparison.OrdinalIgnoreCase)) MboxStatusFlags.ApplyFromHeaders(document);
            }
            ApplyDirectoryProperties(document, file.Id, file.FolderId, file.RelativePath);
            ApplyMaildirFlags(document, file.MaildirFlags);
            // The manifest has the exact time of a message that is still as it was exported. A file time can come from a
            // copy that did not keep it, so the time the last server recorded in the message goes first.
            RefreshReceivedTime(file);
            if (file.ReceivedTime.IsExact) document.ReceivedDate = file.ReceivedTime.Value;
            // An Outlook item without a received time, such as a draft or a contact, was never received.
            else if (!isOutlookItem) document.ReceivedDate ??= file.ReceivedTime.Value;
            EmailStoreItemReadParts loadedParts = EmailStoreItemReadParts.All;
            if (!includeAttachmentContent) loadedParts &= ~EmailStoreItemReadParts.AttachmentContent;
            if (!includeEmbeddedMessages) loadedParts &= ~EmailStoreItemReadParts.EmbeddedItems;
            return new EmailStoreItem(file.Id, file.FolderId, document,
                loadedParts: loadedParts, format: EmailStoreFormat.MailboxDirectory) { OriginalMessage = original };
        }
    }

    public byte[]? ReadOriginalMessage(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        if (TryGetAggregate(reference, out AggregateItem aggregate)) {
            ValidateDbxCatalog(cancellationToken);
            byte[]? stored = (aggregate.Backend as IEmailStoreOriginalMessageBackend)?.ReadOriginalMessage(aggregate.Reference, cancellationToken);
            ValidateDbxCatalog(cancellationToken);
            return stored;
        }
        if (!_filesById.TryGetValue(reference.Id.Value, out MailboxFile? file) || file.FolderId != reference.FolderId.Value ||
            reference.IsAssociated || reference.IsOrphaned) throw new KeyNotFoundException("The item reference does not belong to this mailbox-directory session.");
        using FileStream stream = OpenRegularMailboxFile(file.Path);
        ValidateFileSource(file, stream, cancellationToken);
        if (EmailDocumentReader.HasOutlookSignature(stream)) return null;
        stream.Position = 0;
        byte[]? message = file.IsEmlx
            ? EmlxStoreReader.ReadOriginalMessage(stream, Path.GetFileName(file.Path), _options, cancellationToken)
            : EmailByteReader.ReadAll(stream, _options.MaxMessageBytes, cancellationToken);
        ValidateFileSource(file, stream, cancellationToken);
        if (HasOutlookName(file.Path) && EmailDocumentReader.DetectMessageFormat(message!, cancellationToken) != EmailFileFormat.Eml) return null;
        return message;
    }

    public void Dispose() => _resources.Dispose();

    private void ValidateFileSource(MailboxFile file, Stream input, CancellationToken cancellationToken) {
        // Directory catalogs remain lazy: pin each selected file at its first projection.
        if (file.SourceGuard == null) file.SourceGuard = new EmailStoreSourceGuard(input, file.Length,
            _options.MaxInputBytes, _resources.Dispose, cancellationToken);
        // Each file is a source of its own, so a bulk read compares its content before and after it is read.
        else if (_bulkReads > 0) file.SourceGuard.ValidateComplete(input, cancellationToken);
        else file.SourceGuard.Validate(input, cancellationToken);
    }

    private Stream? OpenPartialPart(MailboxFile message, string part, CancellationToken cancellationToken) {
        string name = Path.GetFileName(message.Path);
        const string suffix = ".partial.emlx";
        if (!name.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) return null;
        string identifier = name.Substring(0, name.Length - suffix.Length);
        if (identifier.Length == 0 || identifier.Any(value => value < '0' || value > '9')) return null;
        string directory = Path.GetDirectoryName(message.Path)!;
        if (Path.GetFileName(directory) != "Messages") return null;
        string path = Path.Combine(Path.GetDirectoryName(directory)!, "Attachments", identifier, part);
        // Only files captured inside the caller-selected root can supply a part; a MIME filename never becomes a path.
        if (!_partialFiles.TryGetValue(path, out List<MailboxFile>? files) || files.Count != 1) return null;
        FileStream input = OpenRegularMailboxFile(files[0].Path);
        try {
            ValidateFileSource(files[0], input, cancellationToken);
            return new EmailStoreValidatedReadStream(input, stream => ValidateFileSource(files[0], stream, cancellationToken), cancellationToken);
        }
        catch { input.Dispose(); throw; }
    }

    private bool TryGetAggregate(EmailStoreItemReference reference, out AggregateItem aggregate) {
        aggregate = null!;
        if (!_aggregateItems.TryGetValue(reference.Id.Value, out AggregateItem? found)) return false;
        aggregate = found;
        if (reference.FolderId.Value != aggregate.FolderId || reference.IsAssociated || reference.IsOrphaned) {
            throw new KeyNotFoundException("The item reference does not belong to this mailbox-directory session.");
        }
        return true;
    }

    /// <summary>Whether the properties of the item itself are missing, and not only those of one of its attachments.</summary>
    private static bool IsUnreadableItem(EmailDiagnostic diagnostic) =>
        diagnostic.Code == "EMAIL_MSG_PROPERTIES_TRUNCATED" && diagnostic.Location == "__properties_version1.0";

    private void ApplyDirectoryProperties(EmailDocument document, string id, string folderId, string relativePath) {
        document.Properties["EmailStore:ContainerFormat"] = Format.ToString();
        document.Properties["EmailStore:ItemId"] = id;
        document.Properties["EmailStore:FolderId"] = folderId;
        document.Properties["EmailStore:RelativePath"] = relativePath;
    }

    private void AddDiagnostic(EmailDiagnostic diagnostic, string? source = null) {
        const int maximum = 10_000;
        if (_diagnostics.Count > maximum) return;
        string? location = source == null ? diagnostic.Location : diagnostic.Location == null
            ? source : string.Concat(source, "/", diagnostic.Location);
        string key = string.Concat(diagnostic.Code.Length, ":", diagnostic.Code,
            diagnostic.Message.Length, ":", diagnostic.Message, ":", (int)diagnostic.Severity, ":", location);
        if (!_diagnosticKeys.Add(key)) return;
        if (_diagnostics.Count == maximum) {
            _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_DIAGNOSTICS_TRUNCATED",
                "Additional mailbox-directory diagnostics were omitted after the 10,000-entry limit.",
                OfficeDiagnosticSeverity.Warning));
            _diagnosticKeys.Clear();
            return;
        }
        _diagnostics.Add(diagnostic.At(location));
    }

    private long AddBounded(long current, long length) {
        if (length < 0 || current > _options.MaxInputBytes - length) {
            long actual = length > long.MaxValue - current ? long.MaxValue : current + length;
            throw EmailStoreLimit.Exceeded(
                nameof(EmailStoreReaderOptions.MaxInputBytes), actual, _options.MaxInputBytes);
        }
        return current + length;
    }

    private string ToRelativePath(string fullPath) {
        string normalized = Path.GetFullPath(fullPath);
        if (normalized.StartsWith(_root, _rootComparison)) {
            return normalized.Substring(_root.Length).Replace('\\', '/');
        }
        string rootWithoutSeparator = TrimTrailingDirectorySeparators(_root);
        return string.Equals(normalized, rootWithoutSeparator, _rootComparison)
            ? string.Empty
            : normalized;
    }

    private static string GetLogicalFolderPath(string relativeDirectory) {
        string[] parts = relativeDirectory.Replace('\\', '/')
            .Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        int firstMailbox = Array.FindIndex(parts, part => part.EndsWith(".mbox", StringComparison.OrdinalIgnoreCase));
        string[] mailboxParts = parts.Skip(firstMailbox < 0 ? parts.Length : firstMailbox)
            .Where(part => part.EndsWith(".mbox", StringComparison.OrdinalIgnoreCase))
            .Select(part => part.Substring(0, part.Length - 5))
            .Where(part => part.Length > 0)
            .ToArray();
        if (mailboxParts.Length > 0) return string.Join("/", parts.Take(firstMailbox).Concat(mailboxParts));
        int length = parts.Length;
        if (length > 0 && (string.Equals(parts[length - 1], "cur", StringComparison.OrdinalIgnoreCase) ||
                           string.Equals(parts[length - 1], "new", StringComparison.OrdinalIgnoreCase) ||
                           string.Equals(parts[length - 1], "Messages", StringComparison.OrdinalIgnoreCase))) {
            length--;
        }
        if (length == 0) return ".";
        string[] visible = parts.Take(length)
            .Select(part => part.Length > 1 && part[0] == '.' ? part.Substring(1) : part)
            .ToArray();
        return string.Join("/", visible);
    }

    private void CopyDiagnostics(IEnumerable<EmailDiagnostic> diagnostics, string location) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            AddDiagnostic(EmailDiagnostic.ForStore(
                diagnostic.Code,
                diagnostic.Message,
                diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                diagnostic.Location == null ? location : string.Concat(location, "/", diagnostic.Location)));
        }
    }

    private bool IsEmlx(FileInfo file) {
        if (!file.Name.EndsWith(".emlx", StringComparison.OrdinalIgnoreCase)) return false;
        string? parent = file.Directory?.Name;
        if (!string.Equals(parent, "cur", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(parent, "new", StringComparison.OrdinalIgnoreCase)) return true;
        try {
            if (!TryOpenRegularMailboxFile(file.FullName, 4 * 1024, out FileStream stream)) {
                return false;
            }
            using (stream) {
                return EmlxStoreReader.HasEnvelopePrefix(stream);
            }
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
            return false;
        }
    }

    internal static string? ParseMaildirFlags(string name, string? parentDirectoryName) {
        ArgumentNullException.ThrowIfNull(name);
        if (!string.Equals(parentDirectoryName, "cur", StringComparison.OrdinalIgnoreCase)) return null;
        int marker = name.LastIndexOf(":2,", StringComparison.Ordinal);
        if (marker <= 0) return null;
        string flags = name.Substring(marker + 3);
        for (int index = 0; index < flags.Length; index++) {
            char value = flags[index];
            if (value < 'A' || value > 'Z') return null;
        }
        return flags;
    }

    internal static void ApplyMaildirFlags(EmailDocument document, string? flags) {
        ArgumentNullException.ThrowIfNull(document);
        if (flags == null) return;
        document.MessageMetadata.IsDraft = flags.IndexOf('D') >= 0;
        document.MessageMetadata.IsRead = flags.IndexOf('S') >= 0;
        document.Properties["Emlx:Flag:Flagged"] = flags.IndexOf('F') >= 0;
        document.Properties["Emlx:Flag:Forwarded"] = flags.IndexOf('P') >= 0;
        document.Properties["Emlx:Flag:Answered"] = flags.IndexOf('R') >= 0;
        document.Properties["Emlx:Flag:Deleted"] = flags.IndexOf('T') >= 0;
    }

    private static string GetFolderId(string path) =>
        string.Concat("directory:folder:", path);

    private static string? GetParentPath(string path) {
        if (path == ".") return null;
        int slash = path.LastIndexOf('/');
        return slash < 0 ? null : path.Substring(0, slash);
    }

    private static string GetLastPart(string path) {
        int slash = path.LastIndexOf('/');
        return slash < 0 ? path : path.Substring(slash + 1);
    }

    private static string AppendSeparator(string path) =>
        path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? path
            : string.Concat(path, Path.DirectorySeparatorChar.ToString());

    private sealed class DirectoryCandidate {
        internal DirectoryCandidate(string path, int depth, bool isAttachmentStorage = false) {
            Path = path; Depth = depth; IsAttachmentStorage = isAttachmentStorage;
        }
        internal string Path { get; }
        internal int Depth { get; }
        internal bool IsAttachmentStorage { get; }
    }

    private sealed class MailboxCandidate {
        internal MailboxCandidate(string path, string relativePath, bool isEmlx, string folderPath,
            string? maildirFlags, bool isAggregate = false, bool isAttachmentStorage = false) {
            Path = path;
            RelativePath = relativePath;
            IsEmlx = isEmlx;
            FolderPath = folderPath;
            MaildirFlags = maildirFlags;
            IsAggregate = isAggregate;
            IsAttachmentStorage = isAttachmentStorage;
        }
        internal string Path { get; }
        internal string RelativePath { get; }
        internal bool IsEmlx { get; }
        internal string FolderPath { get; }
        internal string? MaildirFlags { get; }
        internal bool IsAggregate { get; }
        internal bool IsAttachmentStorage { get; }
    }

    private sealed class AggregateItem {
        internal AggregateItem(IEmailStoreSessionBackend backend, EmailStoreItemReference reference,
            string folderId, string relativePath) {
            Backend = backend;
            Reference = reference;
            FolderId = folderId;
            RelativePath = relativePath;
        }
        internal IEmailStoreSessionBackend Backend { get; }
        internal EmailStoreItemReference Reference { get; }
        internal string FolderId { get; }
        internal string RelativePath { get; }
    }

    private sealed class MailboxFile {
        internal MailboxFile(string id, string folderId, string path, string relativePath, bool isEmlx,
            string? maildirFlags, long? length = null) {
            Id = id;
            FolderId = folderId;
            Path = path;
            Length = length ?? new FileInfo(path).Length;
            RelativePath = relativePath;
            IsEmlx = isEmlx;
            MaildirFlags = maildirFlags;
        }
        internal string Id { get; }
        internal string FolderId { get; }
        internal string Path { get; }
        internal long Length { get; }
        internal EmailStoreItemSummary? Summary { get; set; }
        internal EmailStoreSourceGuard? SourceGuard { get; set; }
        internal string RelativePath { get; }
        internal bool IsEmlx { get; }
        internal string? MaildirFlags { get; }
        internal MaildirReceivedTime ReceivedTime { get; set; }
        /// <summary>Whether the received time is the time of the file.</summary>
        internal bool UsesFileTime { get; set; }
    }
}
