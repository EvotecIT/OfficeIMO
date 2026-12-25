using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Opens a Zimbra mailbox export: its folders, messages, contacts, appointments and tasks.</summary>
internal sealed partial class ZimbraStoreSessionBackend : IEmailStoreBulkReadBackend {
    private readonly EmailStoreReaderOptions _options;
    private readonly EmailStoreDiagnosticCollection _diagnostics = new EmailStoreDiagnosticCollection();
    private readonly EmailStoreReadResources _resources;
    private readonly ZimbraArchive _archive;
    private readonly List<Item> _items = new List<Item>();
    private readonly Dictionary<string, Item> _itemsById = new Dictionary<string, Item>(StringComparer.Ordinal);
    private readonly Dictionary<long, ZimbraArchiveItem> _contactsById = new Dictionary<long, ZimbraArchiveItem>();
    private readonly Dictionary<long, string> _tagsById = new Dictionary<long, string>();
    private readonly Dictionary<string, int> _copies = new Dictionary<string, int>(StringComparer.Ordinal);
    private readonly HashSet<string> _folderIds;

    internal ZimbraStoreSessionBackend(Stream stream, string? sourceName, EmailStoreReaderOptions options,
        CancellationToken cancellationToken) {
        _options = options;
        _resources = new EmailStoreReadResources(options);
        SourceLength = stream.Length;
        DisplayName = GetDisplayName(sourceName);
        _archive = ZimbraArchive.Load(stream, options, _diagnostics, cancellationToken);
        _resources.SourceBytes = _archive.Content.Length;
        try {
            if (stream.Length != SourceLength) throw new IOException("The Zimbra export changed while it was being opened.");
            var folders = new ZimbraFolderIndex(_archive, options, _diagnostics);
            IndexItems(folders, cancellationToken);
            Folders = folders.Build(DisplayName);
            _folderIds = new HashSet<string>(Folders.Select(static folder => folder.Id.Value), StringComparer.Ordinal);
        } catch {
            Dispose();
            throw;
        }
    }

    public EmailStoreFormat Format => EmailStoreFormat.ZimbraTgz;
    public string DisplayName { get; }
    public long SourceLength { get; }
    public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => _diagnostics;
    public EmailStoreReadResources Resources => _resources;

    public IDisposable? BeginBulkRead(CancellationToken cancellationToken) => null;

    public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
        CancellationToken cancellationToken) {
        string? folderId = options.FolderId?.Value;
        if (folderId != null && !_folderIds.Contains(folderId)) {
            throw new KeyNotFoundException("The requested folder does not belong to this Zimbra session.");
        }
        if (!options.IncludeRegularItems) yield break;
        HashSet<string>? selected = null;
        if (folderId != null) {
            selected = new HashSet<string>(StringComparer.Ordinal) { folderId };
            // Parents are listed before their children, so one pass finds every descendant.
            if (options.IncludeDescendants) {
                foreach (EmailStoreFolderInfo folder in Folders) {
                    if (folder.ParentId is { } parent && selected.Contains(parent.Value)) selected.Add(folder.Id.Value);
                }
            }
        }
        int count = 0;
        foreach (Item item in _items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (selected != null && !selected.Contains(item.Folder.Id)) continue;
            if (++count > options.MaxItems) yield break;
            yield return new EmailStoreItemReference(item.Id, item.Folder.Id, false, false, item.Summary);
        }
    }

    public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) {
        Item item = GetItem(reference);
        if (item.Summary is { RequiresSourceRead: false } summary) return summary;
        EmailStoreItem read = ReadItem(reference, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.AttachmentContent & ~EmailStoreItemReadParts.EmbeddedItems
        }, cancellationToken);
        return item.Summary = EmailStoreItemSummary.FromItem(read);
    }

    public void Dispose() {
        _resources.Dispose();
        _archive.Dispose();
    }

    private Item GetItem(EmailStoreItemReference reference) {
        if (!_itemsById.TryGetValue(reference.Id.Value, out Item? item) || reference.IsAssociated || reference.IsOrphaned ||
            !string.Equals(reference.FolderId.Value, item.Folder.Id, StringComparison.Ordinal)) {
            throw new KeyNotFoundException("The item reference does not belong to this Zimbra session.");
        }
        return item;
    }

    private void IndexItems(ZimbraFolderIndex folders, CancellationToken cancellationToken) {
        var skipped = new SortedDictionary<string, int>(StringComparer.Ordinal);
        foreach (ZimbraArchiveItem source in _archive.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source.HasMeta) IndexDescribed(source, folders, skipped);
            else if (source.HasContent) IndexFile(source, folders, skipped, cancellationToken);
        }
        foreach (KeyValuePair<string, int> kind in skipped) {
            _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_ITEMS_UNSUPPORTED",
                string.Concat(kind.Value.ToString(CultureInfo.InvariantCulture), " ", kind.Key,
                    " in the export have no place in a mail store and were skipped.")));
        }
    }

    private void IndexDescribed(ZimbraArchiveItem source, ZimbraFolderIndex folders, SortedDictionary<string, int> skipped) {
        OutlookItemKind kind;
        switch (source.Type) {
            case ZimbraItemType.Folder:
            case ZimbraItemType.SearchFolder:
            case ZimbraItemType.Mountpoint:
            case ZimbraItemType.Conversation:
            case ZimbraItemType.Flag:
                return;
            case ZimbraItemType.Tag:
                if (source is { Id: { } tagId, Name: { } tagName }) _tagsById[tagId] = tagName;
                return;
            case ZimbraItemType.Message:
            case ZimbraItemType.Chat:
                if (!source.HasContent) {
                    _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_CONTENT_MISSING",
                        "A message has a description but no content, so it was skipped.", source.Path));
                    return;
                }
                kind = OutlookItemKind.Message;
                break;
            case ZimbraItemType.Contact:
                kind = OutlookItemKind.Contact;
                if (source.Id is { } contactId) _contactsById[contactId] = source;
                break;
            case ZimbraItemType.Appointment:
                kind = OutlookItemKind.Appointment;
                break;
            case ZimbraItemType.Task:
                kind = OutlookItemKind.Task;
                break;
            default:
                Count(skipped, source.Type switch {
                    ZimbraItemType.Document => "documents",
                    ZimbraItemType.Note => "notes",
                    ZimbraItemType.Wiki => "wiki pages",
                    _ => "items of other types"
                });
                return;
        }
        string id = source.Id is { } number
            ? "zimbra:item:" + number.ToString(CultureInfo.InvariantCulture)
            : "zimbra:item:/" + source.Path;
        Add(new Item(id, folders.ForItem(source), source, kind, 0) { Summary = CreateSummary(source, kind) });
    }

    private void IndexFile(ZimbraArchiveItem source, ZimbraFolderIndex folders, SortedDictionary<string, int> skipped,
        CancellationToken cancellationToken) {
        string path = source.Path;
        if (path.EndsWith(".err", StringComparison.OrdinalIgnoreCase)) {
            _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_EXPORT_ERROR",
                "Zimbra could not export the content of an item and left an error marker in its place.", path));
            return;
        }
        if (!ZimbraArchive.IsMailItemName(path)) {
            Count(skipped, "other files");
            return;
        }
        ZimbraFolderNode folder = folders.ForItem(source);
        string id = "zimbra:item:/" + path;
        if (path.EndsWith(".eml", StringComparison.OrdinalIgnoreCase)) {
            Add(new Item(id, folder, source, OutlookItemKind.Message, 0));
            return;
        }
        // One contact or calendar file can hold many cards or events; each becomes an item of its own.
        bool isContact = path.EndsWith(".vcf", StringComparison.OrdinalIgnoreCase);
        IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> parts;
        try {
            parts = ReadParts(source, isContact, cancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException or OfficeInvalidFileException) {
            parts = Array.Empty<KeyValuePair<OutlookItemKind, Func<string>>>();
        }
        if (parts.Count == 0) {
            _diagnostics.Add(EmailStoreDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_CONTENT_INVALID",
                "A contact or calendar file has no readable items.", path));
        }
        for (int part = 0; part < parts.Count; part++) {
            Add(new Item(parts.Count == 1 ? id : string.Concat(id, "#", (part + 1).ToString(CultureInfo.InvariantCulture)),
                folder, source, parts[part].Key, part));
        }
    }

    private void Add(Item item) {
        if (_items.Count >= _options.MaxItemCount) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItemCount), _items.Count + 1L, _options.MaxItemCount);
        }
        // Several revisions of one item share its number.
        string id = item.Id;
        while (_itemsById.ContainsKey(item.Id)) {
            _copies.TryGetValue(id, out int copy);
            _copies[id] = copy = Math.Max(copy, 1) + 1;
            item.Id = string.Concat(id, "~", copy.ToString(CultureInfo.InvariantCulture));
        }
        _itemsById.Add(item.Id, item);
        _items.Add(item);
        item.Folder.ItemCount++;
    }

    private static EmailStoreItemSummary CreateSummary(ZimbraArchiveItem source, OutlookItemKind kind) {
        var document = new EmailDocument {
            OutlookItemKind = kind,
            Subject = source.Subject,
            ReceivedDate = kind == OutlookItemKind.Message ? source.Date : null,
            From = kind == OutlookItemKind.Message ? MimeAddressParser.ParseMany(source.Sender).FirstOrDefault() : null
        };
        return new EmailStoreItemSummary(document, source.HasAttachments, source.IsRead) { RequiresSourceRead = true };
    }

    private static void Count(SortedDictionary<string, int> counts, string kind) {
        counts.TryGetValue(kind, out int count);
        counts[kind] = count + 1;
    }

    private static string GetDisplayName(string? sourceName) {
        string name = sourceName ?? string.Empty;
        foreach (string suffix in new[] { ".tar.gz", ".tgz", ".tar", ".gz" }) {
            if (!name.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) continue;
            name = name.Substring(0, name.Length - suffix.Length);
            break;
        }
        return string.IsNullOrWhiteSpace(name) ? "Mailbox" : name;
    }

    private sealed class Item {
        internal Item(string id, ZimbraFolderNode folder, ZimbraArchiveItem source, OutlookItemKind kind, int part) {
            Id = id;
            Folder = folder;
            Source = source;
            Kind = kind;
            Part = part;
        }

        internal string Id { get; set; }
        internal ZimbraFolderNode Folder { get; }
        internal ZimbraArchiveItem Source { get; }
        internal OutlookItemKind Kind { get; }
        /// <summary>Position inside a contact or calendar file that holds several items.</summary>
        internal int Part { get; }
        internal EmailStoreItemSummary? Summary { get; set; }
    }
}
