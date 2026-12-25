using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Keeps an email-store source open for bounded folder discovery, lightweight item enumeration,
/// and explicit item reads. Sessions are not thread-safe.
/// </summary>
public sealed partial class EmailStoreSession : IDisposable {
    private readonly Stream _stream;
    private readonly bool _leaveOpen;
    private readonly long _originalPosition;
    private readonly EmailStoreReaderOptions _options;
    private readonly IEmailStoreSessionBackend _backend;
    private readonly EmailStoreFolderCatalog _folderCatalog;
    // A PST, OST or NSF is read in place and never hashed, so only these can tell that it changed.
    private readonly long _openedLength;
    private readonly DateTime? _openedWriteTime;
    private bool _disposed;

    private EmailStoreSession(Stream stream, bool leaveOpen, long originalPosition,
        EmailStoreReaderOptions options, IEmailStoreSessionBackend backend) {
        _stream = stream;
        _leaveOpen = leaveOpen;
        _originalPosition = originalPosition;
        _options = options;
        _backend = backend;
        if (IsReadInPlace) {
            _openedLength = stream.Length;
            _openedWriteTime = EmailStoreSourceGuard.GetWriteTime(stream);
        }
        _folderCatalog = new EmailStoreFolderCatalog(backend.Folders);
    }

    /// <summary>Detected store format.</summary>
    public EmailStoreFormat Format { get { ThrowIfDisposed(); return _backend.Format; } }

    /// <summary>Display name declared by the source when available.</summary>
    public string? DisplayName { get { ThrowIfDisposed(); return _backend.DisplayName; } }

    /// <summary>Validated source length.</summary>
    public long SourceLength { get { ThrowIfDisposed(); return _backend.SourceLength; } }

    /// <summary>Lightweight folder catalog. PST/OST item payloads are not read to build it.</summary>
    public IReadOnlyList<EmailStoreFolderInfo> Folders {
        get { ThrowIfDisposed(); return _backend.Folders; }
    }

    /// <summary>Indexed folder navigation for this session.</summary>
    public EmailStoreFolderCatalog FolderCatalog {
        get { ThrowIfDisposed(); return _folderCatalog; }
    }

    /// <summary>Structured diagnostics emitted while opening or reading the session.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics {
        get { ThrowIfDisposed(); return _backend.Diagnostics; }
    }

    /// <summary>
    /// Whether a PST source declares password protection. PST password protection is a checksum-based access
    /// deterrent, not cryptographic content encryption, and OfficeIMO does not claim confidentiality for it.
    /// </summary>
    public bool IsPstPasswordProtected {
        get {
            ThrowIfDisposed();
            return _backend is PstStoreSessionBackend pst && pst.IsPasswordProtected;
        }
    }

    internal bool IsOfficeImoWriterStore {
        get {
            ThrowIfDisposed();
            return _backend is PstStoreSessionBackend pst && pst.IsOfficeImoWriterStore;
        }
    }

    /// <summary>Opens a file with random-access sharing suitable for large PST/OST sources.</summary>
    public static EmailStoreSession Open(string path, EmailStoreReaderOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.EmailStore, () => {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) {
            EmailStoreReaderOptions effective = (options ?? EmailStoreReaderOptions.Defaults).Validated();
            var backend = new MailboxDirectoryStoreSessionBackend(path, effective, cancellationToken);
            return new EmailStoreSession(
                Stream.Null, leaveOpen: true, originalPosition: 0, effective, backend);
        }
        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
            64 * 1024, FileOptions.RandomAccess);
        try {
            return OpenCore(stream, Path.GetFileName(path), (options ?? EmailStoreReaderOptions.Defaults).Validated(),
                leaveOpen: false, originalPosition: 0, cancellationToken, sourcePath: path);
        } catch {
            stream.Dispose();
            throw;
        }
    });

    /// <summary>
    /// Opens a readable, seekable caller stream, which stays open. Its original position is restored when the session is
    /// disposed. Set <see cref="EmailStoreReaderOptions.SourceName"/> when the format follows from the file name.
    /// </summary>
    /// <param name="stream">Readable, seekable source stream.</param>
    /// <param name="options">Limits and the logical source name, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels opening the store.</param>
    public static EmailStoreSession Open(Stream stream, EmailStoreReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Open(stream, options?.SourceName, options, leaveOpen: true, cancellationToken);

    internal static EmailStoreSession Open(Stream stream, string? sourceName,
        EmailStoreReaderOptions? options = null, bool leaveOpen = true,
        CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.EmailStore, () => {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead || !stream.CanSeek) {
            throw new ArgumentException("Email-store streams must be readable and seekable.", nameof(stream));
        }
        long originalPosition = stream.Position;
        return OpenCore(stream, sourceName, (options ?? EmailStoreReaderOptions.Defaults).Validated(),
            leaveOpen, originalPosition, cancellationToken);
    });

    /// <summary>Streams lightweight item references according to the requested folder and recovery scope.</summary>
    /// <remarks><see cref="EmailStoreEnumerationOptions.ForFolder"/> creates the options for one typed folder.</remarks>
    public IEnumerable<EmailStoreItemReference> EnumerateItems(
        EmailStoreEnumerationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        foreach (EmailStoreItemReference reference in _backend.EnumerateItems(
            (options ?? new EmailStoreEnumerationOptions()).Validated(), cancellationToken)) {
            ThrowIfDisposed();
            yield return reference;
        }
    }

    internal void SetPstMailboxMigrationFolders(IEnumerable<EmailStoreFolderId> folders, CancellationToken cancellationToken) {
        ThrowIfDisposed();
        if (_backend is not PstStoreSessionBackend pst) {
            throw new InvalidOperationException("Mailbox migration folder indexing requires a PST session.");
        }
        pst.SetMailboxMigrationFolders(folders, cancellationToken);
    }

    /// <summary>Reads and projects one explicitly selected item.</summary>
    public EmailStoreItem ReadItem(EmailStoreItemReference reference,
        CancellationToken cancellationToken = default) {
        return ReadItem(reference, EmailStoreItemReadOptions.Defaults, cancellationToken);
    }

    /// <summary>Reads only the requested parts of one explicitly selected item when the backend supports it.</summary>
    public EmailStoreItem ReadItem(EmailStoreItemReference reference,
        EmailStoreItemReadOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reference);
        ArgumentNullException.ThrowIfNull(options);
        ThrowIfDisposed();
        options.Validated();
        return ReadItemCore(reference, options, cancellationToken);
    }

    /// <summary>Reads the next item of an operation that called <see cref="BeginItemStream"/>. Its files are deleted at the next one.</summary>
    internal EmailStoreItem ReadStreamedItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ThrowIfDisposed();
        return _backend is IEmailStoreBulkReadBackend bulk
            ? bulk.Resources.ReadStreamed(() => ReadItemCore(reference, options, cancellationToken))
            : ReadItemCore(reference, options, cancellationToken);
    }

    private EmailStoreItem ReadItemCore(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        try {
            return _backend.ReadItem(reference, options, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (
            exception.Owner == OfficeLimitOwners.EmailStore &&
            exception.LimitName == nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytesPerItem) &&
            options.MaxDecodedPropertyBytes < _options.MaxDecodedPropertyBytesPerItem &&
            exception.Limit == options.MaxDecodedPropertyBytes) {
            // Backends take the smaller of the store and read limits; the read limit is the one that stopped this item.
            throw EmailStoreLimit.Exceeded(options.DecodedPropertyLimitName, exception.Actual, exception.Limit);
        }
    }

    /// <summary>
    /// Reads only the small set of source properties needed for browsing and search when the format supports it.
    /// A complete summary already carried by <paramref name="reference"/> is returned without another source read.
    /// Partial PST/OST contents-table rows are enriched from the bounded message metadata properties.
    /// </summary>
    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reference);
        ThrowIfDisposed();
        return reference.Summary is { RequiresSourceRead: false } summary
            ? summary : _backend.ReadSummary(reference, cancellationToken);
    }

    /// <summary>
    /// Materializes the configured store scope as a compatibility convenience. Attachment payloads are omitted
    /// when <see cref="EmailStoreReaderOptions.RetainAttachmentContent"/> is false; use selective session reads for
    /// deferred attachment streams.
    /// </summary>
    public EmailStoreReadResult ReadAll(CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        using IDisposable? bulkRead = BeginBulkRead(cancellationToken);
        var store = new EmailStore { Format = Format, DisplayName = DisplayName };
        var folders = new Dictionary<string, EmailStoreFolder>(StringComparer.Ordinal);
        foreach (EmailStoreFolderInfo info in Folders) {
            var folder = new EmailStoreFolder(info.Id.Value, info.ParentId?.Value, info.Name,
                info.SpecialFolderKind, info.ClassificationSource,
                info.ContainerClass, info.IsSearchFolder, info.MapiProperties);
            folders.Add(info.Id.Value, folder);
            store.MutableFolders.Add(folder);
        }

        var enumerationOptions = new EmailStoreEnumerationOptions {
            IncludeAssociatedItems = _options.IncludeAssociatedItems,
            IncludeOrphanedItems = _options.IncludeOrphanedItems,
            MaxItems = _options.MaxItemCount == int.MaxValue ? int.MaxValue : _options.MaxItemCount + 1
        };
        EmailStoreItemReadOptions materializationOptions = _options.RetainAttachmentContent
            ? EmailStoreItemReadOptions.Defaults
            : new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.AttachmentContent
            };
        int itemCount = 0;
        long totalAttachmentBytes = 0;
        foreach (EmailStoreItemReference reference in EnumerateItems(
            enumerationOptions, cancellationToken)) {
            itemCount++;
            if (itemCount > _options.MaxItemCount) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItemCount),
                    itemCount, _options.MaxItemCount);
            }
            EmailStoreItem item = ReadItem(reference, materializationOptions, cancellationToken);
            if (_options.RetainAttachmentContent) {
                totalAttachmentBytes = EmailStoreAttachmentBudget.AddDocument(
                    item.Document, totalAttachmentBytes, _options.MaxTotalAttachmentBytes);
            }
            EmailStoreFolder folder = folders[reference.FolderId.Value];
            if (reference.IsAssociated) folder.MutableAssociatedItems.Add(item);
            else folder.MutableItems.Add(item);
        }
        return new EmailStoreReadResult(store, Diagnostics.ToArray(), SourceLength);
    }

    // Eager consumers validate the complete source before their result can escape.
    internal IDisposable? BeginBulkRead(CancellationToken cancellationToken) {
        ThrowIfDisposed();
        return (_backend as IEmailStoreBulkReadBackend)?.BeginBulkRead(cancellationToken);
    }

    private bool IsReadInPlace => _backend is PstStoreSessionBackend || _backend is NsfStoreSessionBackend;

    /// <summary>Compares the length and the last write time of a source that no bulk read compares.</summary>
    private void ValidateSourceReadInPlace() {
        if (IsReadInPlace && (_stream.Length != _openedLength || EmailStoreSourceGuard.GetWriteTime(_stream) != _openedWriteTime)) {
            throw new InvalidDataException("The length or the last write time of the source is not the one it was opened with.");
        }
    }

    /// <summary>
    /// Starts a bulk read for an operation that reads summaries only. DBX reads each of them from the source; the other
    /// formats keep them, so a scope would only add its own checks.
    /// </summary>
    private IDisposable? BeginBulkSummaryRead(CancellationToken cancellationToken) =>
        Format == EmailStoreFormat.Dbx ? BeginBulkRead(cancellationToken) : null;

    /// <summary>
    /// Starts a bulk read for an operation that finishes with each item before it reads the next one with
    /// <see cref="ReadStreamedItem"/>, so an export needs room for the files of one item and not of the whole store.
    /// </summary>
    internal IDisposable BeginItemStream(CancellationToken cancellationToken) =>
        new ItemStreamScope(BeginBulkRead(cancellationToken), (_backend as IEmailStoreBulkReadBackend)?.Resources.BeginItemStream());

    private sealed class ItemStreamScope : IDisposable {
        private readonly IDisposable? _bulkRead;
        private readonly IDisposable? _release;

        internal ItemStreamScope(IDisposable? bulkRead, IDisposable? release) {
            _bulkRead = bulkRead;
            _release = release;
        }

        public void Dispose() {
            try { _release?.Dispose(); }
            finally { _bulkRead?.Dispose(); }
        }
    }

    /// <summary>Closes owned sources or restores the position of a caller-owned stream.</summary>
    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        try {
            _backend.Dispose();
        } finally {
            try {
                if (_leaveOpen) {
                    if (_stream.CanSeek) _stream.Position = _originalPosition;
                } else {
                    _stream.Dispose();
                }
            } finally {
                _snapshotWorkspace?.Dispose();
            }
        }
    }

    private static EmailStoreSession OpenCore(Stream stream, string? sourceName,
        EmailStoreReaderOptions options, bool leaveOpen, long originalPosition,
        CancellationToken cancellationToken, bool isSnapshot = false, string? sourcePath = null) {
        if (stream.Length > options.MaxInputBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxInputBytes),
                stream.Length, options.MaxInputBytes);
        }
        EmailStoreFormat format = EmailStoreReader.DetectFormat(stream, sourceName, out bool isDbxCatalog);
        stream.Position = 0;
        try {
            if (isDbxCatalog) {
                if (sourcePath == null || !DbxDatabase.IsCatalogFileName(sourcePath))
                    throw new InvalidDataException("Open Folders.dbx by its original file name to resolve its local mailboxes.");
                string catalogPath = Path.GetFullPath(sourcePath);
                string root = Path.GetDirectoryName(catalogPath)!;
                var directory = new MailboxDirectoryStoreSessionBackend(root, options, cancellationToken, catalogPath);
                return new EmailStoreSession(stream, leaveOpen, originalPosition, options, directory);
            }

            IEmailStoreSessionBackend backend;
            switch (format) {
                case EmailStoreFormat.Pst:
                case EmailStoreFormat.Ost:
                    backend = new PstStoreSessionBackend(stream, format, options, cancellationToken);
                    break;
                case EmailStoreFormat.Olm:
                    backend = new OlmStoreSessionBackend(stream, sourceName, options, cancellationToken, isSnapshot);
                    break;
                case EmailStoreFormat.Emlx:
                    backend = new EmlxStoreSessionBackend(stream, sourceName, options, cancellationToken, isSnapshot);
                    break;
                case EmailStoreFormat.Mbox:
                    backend = new MboxStoreSessionBackend(
                        stream, sourceName, options, cancellationToken, isSnapshot);
                    break;
                case EmailStoreFormat.Dbx:
                    backend = new DbxStoreSessionBackend(stream, sourceName, options, cancellationToken, isSnapshot);
                    break;
                case EmailStoreFormat.ZimbraTgz:
                    backend = new ZimbraStoreSessionBackend(stream, sourceName, options, cancellationToken);
                    break;
                case EmailStoreFormat.Nsf:
                    backend = new NsfStoreSessionBackend(stream, sourceName, options, cancellationToken);
                    break;
                default:
                    throw new InvalidDataException("The source is not a supported email-store artifact.");
            }
            return new EmailStoreSession(stream, leaveOpen, originalPosition, options, backend);
        } catch {
            if (leaveOpen) {
                if (stream.CanSeek) stream.Position = originalPosition;
            } else {
                stream.Dispose();
            }
            throw;
        }
    }

    private void ThrowIfDisposed() {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailStoreSession));
    }

    private static bool Matches(EmailStoreQuery query, EmailStoreItemSummary summary) {
        if (query.ItemKind.HasValue && summary.OutlookItemKind != query.ItemKind.Value) return false;
        if (query.SubjectContains != null && !Contains(summary.Subject, query.SubjectContains)) return false;
        if (query.SenderContains != null &&
            !AddressContains(summary.From, query.SenderContains) &&
            !AddressContains(summary.Sender, query.SenderContains)) return false;
        DateTimeOffset? timestamp = summary.ReceivedAt ?? summary.SentAt;
        if (query.Since.HasValue && (!timestamp.HasValue || timestamp.Value < query.Since.Value)) return false;
        if (query.Before.HasValue && (!timestamp.HasValue || timestamp.Value >= query.Before.Value)) return false;
        if (query.HasAttachments.HasValue && summary.HasAttachments != query.HasAttachments) return false;
        if (query.IsRead.HasValue && summary.IsRead != query.IsRead) return false;
        return true;
    }

    private static bool AddressContains(OfficeIMO.Email.EmailAddress? address, string value) =>
        address != null && (Contains(address.Address, value) ||
            Contains(address.DisplayName, value) || Contains(address.RawValue, value));

    private static bool Contains(string? text, string value) =>
        text != null && text.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;

}
