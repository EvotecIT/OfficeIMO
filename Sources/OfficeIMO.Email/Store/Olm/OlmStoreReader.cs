using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Email;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>Reads Outlook for Mac archives through bounded ZIP and XML primitives.</summary>
internal sealed partial class OlmStoreReader : IDisposable {
    private readonly EmailStoreReaderOptions _options;
    private readonly bool _isolateItemFailures;
    private readonly EmailStoreDiagnosticCollection _diagnostics = new EmailStoreDiagnosticCollection();
    // Isolated entry and item failures, kept apart from the capped diagnostic catalog so each one still has a
    // recovery row. Their number is bounded by the entry and item limits.
    private readonly List<EmailDiagnostic> _isolatedFailures = new List<EmailDiagnostic>();
    private readonly Dictionary<string, EmailStoreFolder> _folders =
        new Dictionary<string, EmailStoreFolder>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, ZipArchiveEntry> _entries =
        new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
    private EmailStoreContents _store = null!;
    private CancellationToken _cancellationToken;
    private int _itemCount;
    private long _totalAttachmentBytes;
    private OlmDecodedArchiveBudget _decodedArchiveBudget = null!;
    private Action<EmailStoreItem, string, int, OutlookItemKind>? _catalogItem;
    private EmailStoreItemReadOptions? _readOptions;
    private EmailReadWorkspace? _workspace;
    private string? _selectedEntryPath;
    private OlmRecordReader? _selectedRecords;

    /// <param name="options">Reader limits.</param>
    /// <param name="isolateItemFailures">
    /// When true, an item that cannot be projected within the per-item limits, or an XML entry over the XML
    /// limits, is reported with a diagnostic and skipped instead of failing the whole catalog. Recovery uses this;
    /// normal reads stay strict.
    /// </param>
    internal OlmStoreReader(EmailStoreReaderOptions options, bool isolateItemFailures = false) {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _isolateItemFailures = isolateItemFailures;
    }

    internal EmailStoreReadResult ReadArchive(ZipArchive archive, string? sourceName, long sourceLength,
        CancellationToken cancellationToken,
        Action<EmailStoreItem, string, int, OutlookItemKind>? catalogItem = null) {
        _cancellationToken = cancellationToken;
        _catalogItem = catalogItem;
        _decodedArchiveBudget = new OlmDecodedArchiveBudget(_options.MaxArchiveDecodedBytes);
        _store = new EmailStoreContents { Format = EmailStoreFormat.Olm, DisplayName = GetDisplayName(sourceName) };
        IndexArchive(archive);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (IsXmlEntry(entry) && IsIndexedEntry(entry)) ReadXmlEntry(entry);
        }
        _catalogItem = null;
        return new EmailStoreReadResult(_store, _diagnostics.AsReadOnly(), sourceLength);
    }

    internal EmailStoreItem ReadSelected(string entryPath, int index, OutlookItemKind kind,
        string id, string folderId, EmailStoreItemReadOptions options,
        EmailReadWorkspace? workspace, CancellationToken cancellationToken) {
        _cancellationToken = cancellationToken;
        _readOptions = options;
        _workspace = workspace;
        _decodedArchiveBudget = new OlmDecodedArchiveBudget(_options.MaxArchiveDecodedBytes);
        try {
            if (_selectedEntryPath != entryPath || _selectedRecords == null) {
                if (!TryNormalizeArchivePath(entryPath, out string normalized) || !_entries.TryGetValue(normalized, out ZipArchiveEntry? entry))
                    throw new InvalidDataException("The indexed OLM entry is no longer available.");
                // One entry stays open so multi-record Contacts/Calendar entries are not
                // decompressed once per selected record. The session requires a stable source.
                Dispose();
                _selectedRecords = OpenRecords(entry);
                _selectedEntryPath = entryPath;
            }
            XElement item = ReadSelectedRecord(index, kind);
            return CreateItem(item, kind, id, folderId, entryPath, entryPath + "#" + index.ToString(CultureInfo.InvariantCulture));
        } finally {
            _readOptions = null;
            _workspace = null;
        }
    }

    private XElement ReadSelectedRecord(int index, OutlookItemKind kind) {
        OlmRecordReader records = _selectedRecords!;
        records.CancellationToken = _cancellationToken;
        XElement? item;
        try {
            item = records.Read(index);
        } catch {
            // The position inside the entry is unknown after a failure or a cancellation.
            Dispose();
            throw;
        }
        return item != null && records.Kind == kind ? item
            : throw new InvalidDataException("The indexed OLM item is no longer available.");
    }

    /// <summary>Closes the entry that selected reads keep open.</summary>
    public void Dispose() {
        _selectedRecords?.Dispose();
        _selectedRecords = null;
        _selectedEntryPath = null;
    }

    internal IReadOnlyList<EmailDiagnostic> Diagnostics => _diagnostics;

    /// <summary>Entries and items skipped in isolation mode, each one reported even after the diagnostic cap.</summary>
    internal IReadOnlyList<EmailDiagnostic> IsolatedFailures => _isolatedFailures;

    private void AddFailure(EmailDiagnostic diagnostic) {
        _diagnostics.Add(diagnostic);
        if (_isolateItemFailures) _isolatedFailures.Add(diagnostic);
    }

    private void IndexArchive(ZipArchive archive) {
        if (archive.Entries.Count > _options.MaxArchiveEntries) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxArchiveEntries),
                archive.Entries.Count, _options.MaxArchiveEntries);
        }

        long decodedBytes = 0;
        foreach (ZipArchiveEntry entry in archive.Entries) {
            _cancellationToken.ThrowIfCancellationRequested();
            long length = entry.Length;
            if (length > _options.MaxArchiveEntryBytes) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes),
                    length, _options.MaxArchiveEntryBytes);
            }
            decodedBytes = AddBounded(decodedBytes, length,
                nameof(EmailStoreReaderOptions.MaxArchiveDecodedBytes), _options.MaxArchiveDecodedBytes);

            if (!TryNormalizeArchivePath(entry.FullName, out string normalized)) {
                AddIgnoredArchiveEntryDiagnostic(entry, "EMAIL_STORE_OLM_UNSAFE_ENTRY_PATH",
                    "An archive entry with an unsafe path was ignored.", entry.FullName);
                continue;
            }
            if (entry.Name.Length == 0) {
                IndexEmptyMessageFolder(normalized);
                continue;
            }
            if (_entries.ContainsKey(normalized)) {
                AddIgnoredArchiveEntryDiagnostic(entry, "EMAIL_STORE_OLM_DUPLICATE_ENTRY",
                    "A duplicate archive entry path was ignored to keep archive resolution deterministic.", normalized);
            } else {
                _entries.Add(normalized, entry);
            }
        }
    }

    private void AddIgnoredArchiveEntryDiagnostic(ZipArchiveEntry entry, string code, string message, string location) {
        _diagnostics.Add(IsXmlEntry(entry)
            ? EmailDiagnostic.CatalogOmission(code, message, location)
            : EmailDiagnostic.ForStore(code, message, OfficeDiagnosticSeverity.Warning, location));
    }

    private void IndexEmptyMessageFolder(string normalizedPath) {
        string[] parts = normalizedPath.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        int markerIndex = Array.FindIndex(parts, part =>
            string.Equals(part, "com.microsoft.__Messages", StringComparison.OrdinalIgnoreCase));
        if (markerIndex < 0 || parts.Any(part =>
                string.Equals(part, "com.microsoft.__Attachments", StringComparison.OrdinalIgnoreCase))) return;
        string[] visible = parts.Where((_, index) => index != markerIndex).ToArray();
        if (visible.Length > 0) GetOrCreateFolder(string.Join("/", visible));
    }

    private bool IsIndexedEntry(ZipArchiveEntry entry) {
        if (!TryNormalizeArchivePath(entry.FullName, out string normalized) ||
            !_entries.TryGetValue(normalized, out ZipArchiveEntry? indexed)) return false;
        return ReferenceEquals(indexed, entry);
    }

    private void ReadXmlEntry(ZipArchiveEntry entry) {
        string location = entry.FullName;
        try {
            using OlmRecordReader records = OpenRecords(entry);
            records.CancellationToken = _cancellationToken;
            // The whole entry has to be well formed before one of its records is listed.
            int count = records.ReadToEnd();
            if (records.Kind is { } kind) {
                ReadItems(entry, records, count, kind);
            } else {
                _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_XML_UNSUPPORTED",
                    "This XML entry is outside the supported OLM item collections and was not projected.",
                    OfficeDiagnosticSeverity.Warning, location));
            }
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.EmailStore && _isolateItemFailures &&
                                                                 exception.LimitName != nameof(EmailStoreReaderOptions.MaxItems)) {
            AddFailure(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_XML_INVALID", exception.Message,
                OfficeDiagnosticSeverity.Error, location));
        } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.EmailStore) {
            throw;
        } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException ||
                                             exception is IOException) {
            AddFailure(EmailDiagnostic.ForStore(
                "EMAIL_STORE_OLM_XML_INVALID",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                location));
        }
    }

    private void ReadItems(ZipArchiveEntry entry, OlmRecordReader records, int count, OutlookItemKind kind) {
        EmailStoreFolder folder = GetOrCreateFolder(GetFolderPath(entry.FullName));
        for (int index = 0; index < count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            _itemCount++;
            if (_itemCount > _options.MaxItems) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItems),
                    _itemCount, _options.MaxItems);
            }

            string id = string.Concat("olm:item:", NormalizeSlashes(entry.FullName), "#", index.ToString(CultureInfo.InvariantCulture));
            string location = string.Concat(entry.FullName, "#", index.ToString(CultureInfo.InvariantCulture));
            EmailStoreItem projected;
            try {
                XElement item = records.Read(index) ?? throw new InvalidDataException("The OLM source changed while it was being read.");
                projected = CreateItem(item, kind, id, folder.Id.Value, entry.FullName, location);
            } catch (Exception exception) when (_isolateItemFailures && (exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
                                                                         exception is InvalidDataException ||
                                                                         exception is FormatException ||
                                                                         exception is XmlException)) {
                AddFailure(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_ITEM_UNREADABLE", exception.Message,
                    OfficeDiagnosticSeverity.Error, location));
                continue;
            }
            if (_catalogItem != null) _catalogItem(projected, entry.FullName, index, kind);
            else folder.MutableItems.Add(projected);
        }
    }

    private EmailStoreItem CreateItem(XElement item, OutlookItemKind kind, string id, string folderId, string entryPath, string location) {
        _totalAttachmentBytes = 0;
        long decodedPropertyBytes = CountItemPropertyBytes(item);
        EmailDocument document = ProjectItem(item, kind, id, folderId, entryPath, location);
        long maximum = Math.Min(_options.MaxDecodedPropertyBytes,
            _readOptions?.MaxDecodedPropertyBytes ?? long.MaxValue);
        if (document.Properties.TryGetValue("Olm:StructuredProperties", out object? structured) && structured is string[] fragments) {
            foreach (string fragment in fragments)
                decodedPropertyBytes = AddBounded(decodedPropertyBytes, Encoding.UTF8.GetByteCount(fragment),
                    nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), maximum);
        }
        if (document.Properties.TryGetValue("Olm:ItemAttributes", out object? attributes) && attributes is string attributeXml)
            decodedPropertyBytes = AddBounded(decodedPropertyBytes, Encoding.UTF8.GetByteCount(attributeXml),
                nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), maximum);
        EmailStoreItemReadParts parts = _readOptions?.Parts ?? EmailStoreItemReadParts.All;
        if (_catalogItem != null || (_readOptions == null && !_options.RetainAttachmentContent))
            parts &= ~EmailStoreItemReadParts.AttachmentContent;
        if ((parts & EmailStoreItemReadParts.Bodies) == 0) { document.Body.Text = null; document.Body.Html = null; document.Body.Rtf = null; }
        if ((parts & EmailStoreItemReadParts.Recipients) == 0) document.RecipientList.Clear();
        if ((parts & EmailStoreItemReadParts.AttachmentMetadata) == 0) document.AttachmentList.Clear();
        return new EmailStoreItem(id, folderId, document, loadedParts: parts, format: EmailStoreFormat.Olm) {
            DecodedPropertyBytes = decodedPropertyBytes
        };
    }

    private OlmRecordReader OpenRecords(ZipArchiveEntry entry) {
        OlmDecodedArchiveBudget? budget = _decodedArchiveBudget;
        return new OlmRecordReader(() => {
            // The first pass counts towards the archive. Reading the same content again does not, but keeps its own bounds.
            OlmDecodedArchiveBudget current = budget ?? new OlmDecodedArchiveBudget(_options.MaxArchiveDecodedBytes);
            budget = null;
            return OpenDecodedEntry(entry, _options.MaxArchiveEntryBytes, nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes), current);
        }, _options);
    }

    private long CountItemPropertyBytes(XElement item) {
        long bytes = 0;
        long properties = item.Descendants().LongCount() + item.DescendantsAndSelf().Attributes().LongCount();
        if (properties > _options.MaxPropertiesPerItem)
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem), properties, _options.MaxPropertiesPerItem);
        long maximum = Math.Min(_options.MaxDecodedPropertyBytes,
            _readOptions?.MaxDecodedPropertyBytes ?? long.MaxValue);
        foreach (string value in item.DescendantsAndSelf().Select(element => element.Name.ToString())
            .Concat(item.DescendantNodes().OfType<XText>().Select(node => node.Value))
            .Concat(item.DescendantsAndSelf().Attributes().Select(attribute => attribute.Name.ToString() + attribute.Value))) {
            _cancellationToken.ThrowIfCancellationRequested();
            bytes = checked(bytes + Encoding.UTF8.GetByteCount(value));
            if (bytes > maximum)
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), bytes, maximum);
        }
        return bytes;
    }

    private Stream OpenDecodedEntry(ZipArchiveEntry entry, long maximumBytes,
        string limitName = nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes), OlmDecodedArchiveBudget? budget = null) =>
        new OlmDecodedEntryStream(entry.Open(), maximumBytes, limitName, budget ?? _decodedArchiveBudget);

    private EmailStoreFolder GetOrCreateFolder(string path) {
        string normalized = NormalizeSlashes(path).Trim('/');
        if (normalized.Length == 0) normalized = "Archive";
        string[] parts = normalized.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        // Every level keeps its whole path, so a very deep one takes far more memory than its entry name.
        if (parts.Length > _options.MaxDirectoryDepth) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDirectoryDepth),
                parts.Length, _options.MaxDirectoryDepth);
        }
        string currentPath = string.Empty;
        string? parentId = null;
        EmailStoreFolder? folder = null;
        foreach (string part in parts) {
            currentPath = currentPath.Length == 0 ? part : string.Concat(currentPath, "/", part);
            if (!_folders.TryGetValue(currentPath, out folder)) {
                if (_folders.Count >= _options.MaxFolders) {
                    throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxFolders),
                        _folders.Count + 1L, _options.MaxFolders);
                }
                string id = string.Concat("olm:folder:", currentPath);
                folder = new EmailStoreFolder(id, parentId, part);
                _folders.Add(currentPath, folder);
                _store.MutableFolders.Add(folder);
            }
            parentId = folder.Id.Value;
        }
        return folder!;
    }

    private static string GetFolderPath(string entryPath) {
        string normalized = NormalizeSlashes(entryPath).Trim('/');
        int slash = normalized.LastIndexOf('/');
        if (slash < 0) return "Archive";
        string[] parts = normalized.Substring(0, slash)
            .Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        string[] visible = parts.Where(part =>
                !string.Equals(part, "com.microsoft.__Messages", StringComparison.OrdinalIgnoreCase))
            .ToArray();
        return visible.Length == 0 ? "Archive" : string.Join("/", visible);
    }

    private static bool IsXmlEntry(ZipArchiveEntry entry) {
        return entry.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
    }

    private static string? GetDisplayName(string? sourceName) {
        if (string.IsNullOrWhiteSpace(sourceName)) return null;
        try {
            return Path.GetFileNameWithoutExtension(sourceName);
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException) {
            return sourceName;
        }
    }

    internal static bool TryNormalizeArchivePath(string path, out string normalized) {
        normalized = NormalizeSlashes(path).Trim().TrimEnd('/');
        if (normalized.Length == 0 || normalized[0] == '/' || normalized.IndexOf('\0') >= 0) return false;
        if (normalized.Any(char.IsControl)) return false;
        string[] parts = normalized.Split('/');
        for (int index = 0; index < parts.Length; index++) {
            string part = parts[index];
            if (part.Length == 0 || part == "." || part == "..") return false;
            if (index == 0 && part.Length == 2 && char.IsLetter(part[0]) && part[1] == ':') return false;
        }
        return true;
    }

    private static string NormalizeSlashes(string value) {
        return value.Replace('\\', '/');
    }

    private static long AddBounded(long current, long value, string limitName, long limit) {
        if (value < 0 || current > limit - value) {
            long actual = value > long.MaxValue - current ? long.MaxValue : current + value;
            throw EmailStoreLimit.Exceeded(limitName, actual, limit);
        }
        return current + value;
    }
}
