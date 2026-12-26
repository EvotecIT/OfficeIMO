using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>One item of a Zimbra export: its description, its content, or both.</summary>
internal sealed class ZimbraArchiveItem {
    private const int MaxIndexedText = 1024;

    internal ZimbraArchiveItem(string path) => Path = path;

    /// <summary>Archive path of the content; the description has the same path followed by <c>.meta</c>.</summary>
    internal string Path { get; }
    internal long MetaOffset { get; private set; }
    internal int MetaLength { get; private set; }
    internal bool HasMeta => MetaLength > 0;
    internal long ContentOffset { get; private set; }
    internal long ContentLength { get; private set; } = -1;
    internal bool HasContent => ContentLength >= 0;
    internal bool FileIsRead { get; private set; } = true;
    internal DateTimeOffset? FileDate { get; private set; }
    internal int Type { get; private set; }
    internal long? Id { get; private set; }
    internal long? ParentId { get; private set; }
    internal long? FolderId { get; private set; }
    internal string? Name { get; private set; }
    internal string? Subject { get; private set; }
    internal string? Sender { get; private set; }
    internal DateTimeOffset? Date { get; private set; }
    internal bool IsRead { get; private set; }
    internal bool HasAttachments { get; private set; }
    /// <summary>Default view of a folder: the item type it was created for.</summary>
    internal long? FolderView { get; private set; }

    internal void SetContent(long offset, long length, int mode, long seconds) {
        ContentOffset = offset;
        ContentLength = length;
        // Zimbra marks unread messages by taking the owner's write permission away.
        FileIsRead = (mode & 0x80) != 0;
        FileDate = ZimbraItemMetadata.FromSeconds(seconds);
    }

    internal void SetMetadata(ZimbraItemMetadata metadata, long offset, int length, int maximumValues) {
        MetaOffset = offset;
        MetaLength = length;
        Type = metadata.Type;
        Id = metadata.Id;
        ParentId = metadata.ParentId;
        FolderId = metadata.FolderId;
        Name = Shorten(metadata.Name);
        Subject = Shorten(metadata.Subject);
        Sender = Shorten(metadata.Sender);
        Date = metadata.Date;
        IsRead = metadata.IsRead;
        HasAttachments = metadata.Flags.IndexOf('a') >= 0;
        if (Type is ZimbraItemType.Folder or ZimbraItemType.SearchFolder) {
            FolderView = ZimbraEncodedValue.TryParse(metadata.Encoded, maximumValues)?["vt"].Number;
        }
    }

    // The catalog only needs enough for browsing; the item itself carries the complete values.
    private static string? Shorten(string? value) => value?.Length > MaxIndexedText ? value.Substring(0, MaxIndexedText) : value;
}

/// <summary>Zimbra item type numbers used in item descriptions.</summary>
internal static class ZimbraItemType {
    internal const int Folder = 1;
    internal const int SearchFolder = 2;
    internal const int Tag = 3;
    internal const int Conversation = 4;
    internal const int Message = 5;
    internal const int Contact = 6;
    internal const int Document = 8;
    internal const int Note = 9;
    internal const int Flag = 10;
    internal const int Appointment = 11;
    internal const int Mountpoint = 13;
    internal const int Wiki = 14;
    internal const int Task = 15;
    internal const int Chat = 16;
}

/// <summary>
/// A Zimbra export unpacked once into a private temporary file that the system deletes on close. A gzip stream cannot be
/// read at random positions, and the copy also keeps item reads independent of later changes to the source.
/// </summary>
internal sealed class ZimbraArchive : IDisposable {
    private const int DetectionEntries = 4096;
    private const long DetectionBytes = 4L * 1024 * 1024;
    private const string MetaSuffix = ".meta";
    private readonly List<ZimbraArchiveItem> _items = new List<ZimbraArchiveItem>();
    private readonly List<string> _directories = new List<string>();
    private long _end;

    private ZimbraArchive(FileStream content) => Content = content;

    internal FileStream Content { get; }
    internal IReadOnlyList<ZimbraArchiveItem> Items => _items;
    /// <summary>Directory members in archive order. Exports without descriptions name their folders this way.</summary>
    internal IReadOnlyList<string> Directories => _directories;

    /// <summary>Recognizes a gzip or plain TAR archive whose first file is a Zimbra description or a mail item.</summary>
    internal static bool IsMatch(Stream stream, byte[] header, int count, string? sourceName) {
        bool gzip = IsGzip(header, count);
        bool named = sourceName != null && (sourceName.EndsWith(".tgz", StringComparison.OrdinalIgnoreCase) ||
            sourceName.EndsWith(".tar.gz", StringComparison.OrdinalIgnoreCase));
        if (!stream.CanSeek) return gzip && named;
        if (!gzip && count < 24) return false;
        long position = stream.Position;
        try {
            stream.Position = 0;
            if (!gzip) {
                var block = new byte[OfficeTarFormat.Block];
                if (!OfficeTarFormat.IsHeader(block, Fill(stream, block))) return false;
                stream.Position = 0;
            }
            using Stream? decompressed = gzip ? new GZipStream(stream, CompressionMode.Decompress, leaveOpen: true) : null;
            var reader = new ZimbraTarReader(decompressed ?? stream, DetectionBytes, DetectionEntries, CancellationToken.None);
            bool directories = false;
            while (reader.Next()) {
                if (!reader.IsFile || IsResourceFork(reader.Name)) { directories |= reader.IsDirectory; continue; }
                if (reader.Name.EndsWith(MetaSuffix, StringComparison.OrdinalIgnoreCase)) {
                    return reader.Size <= DetectionBytes && ZimbraItemMetadata.TryParse(reader.ReadContent(DetectionBytes)) != null;
                }
                return IsMailItemName(reader.Name);
            }
            // An export of an empty mailbox has folders and no items; only its name tells it from other archives.
            return directories && named;
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or IOException) {
            return false;
        } finally {
            stream.Position = position;
        }
    }

    internal static ZimbraArchive Load(Stream source, EmailStoreReaderOptions options,
        EmailStoreDiagnosticCollection diagnostics, CancellationToken cancellationToken) {
        var archive = new ZimbraArchive(OfficeTemporaryFile.CreateHandleOnly("officeimo-zimbra-", ".tmp", 64 * 1024,
            FileOptions.RandomAccess));
        try {
            archive.Unpack(source, options, diagnostics, cancellationToken);
            archive.Content.Flush();
            return archive;
        } catch {
            archive.Dispose();
            throw;
        }
    }

    internal byte[] ReadContent(ZimbraArchiveItem item, long maximum, CancellationToken cancellationToken) =>
        ReadBytes(item.ContentOffset, item.ContentLength, maximum, nameof(EmailStoreReaderOptions.MaxMessageBytes), cancellationToken);

    internal ZimbraItemMetadata? ReadMetadata(ZimbraArchiveItem item) => item.HasMeta
        ? ZimbraItemMetadata.TryParse(ReadBytes(item.MetaOffset, item.MetaLength, int.MaxValue,
            nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), CancellationToken.None))
        : null;

    public void Dispose() => Content.Dispose();

    private byte[] ReadBytes(long offset, long length, long maximum, string limitName, CancellationToken cancellationToken) {
        const int blockBytes = 1024 * 1024;
        if (length > maximum || length > int.MaxValue) throw EmailStoreLimit.Exceeded(limitName, length, maximum);
        var bytes = new byte[(int)length];
        Content.Position = offset;
        for (int total = 0; total < bytes.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = Content.Read(bytes, total, Math.Min(blockBytes, bytes.Length - total));
            if (read == 0) throw new EndOfStreamException("The unpacked Zimbra export ended early.");
            total += read;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    private void Unpack(Stream source, EmailStoreReaderOptions options, EmailStoreDiagnosticCollection diagnostics,
        CancellationToken cancellationToken) {
        var latest = new Dictionary<string, ZimbraArchiveItem>(StringComparer.Ordinal);
        var header = new byte[3];
        source.Position = 0;
        int count = Fill(source, header);
        source.Position = 0;
        using Stream? decompressed = IsGzip(header, count) ? new GZipStream(source, CompressionMode.Decompress, leaveOpen: true) : null;
        var reader = new ZimbraTarReader(decompressed ?? source, options.MaxArchiveDecodedBytes, options.MaxArchiveEntries, cancellationToken);
        try {
            while (reader.Next()) ReadMember(reader, latest, options, diagnostics);
            if (!reader.IsComplete) {
                diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_ARCHIVE_TRUNCATED",
                    "The archive has no end marker, so items after its last member may be missing.",
                    lossKind: OfficeConversionLossKind.Failure));
            }
        } catch (InvalidDataException exception) {
            diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED",
                string.Concat("The archive is damaged after ", _items.Count.ToString(CultureInfo.InvariantCulture),
                    " items; the items before the damage stay readable. ", exception.Message),
                severity: OfficeDiagnosticSeverity.Error, lossKind: OfficeConversionLossKind.Failure));
        }
    }

    private void ReadMember(ZimbraTarReader reader, Dictionary<string, ZimbraArchiveItem> latest,
        EmailStoreReaderOptions options, EmailStoreDiagnosticCollection diagnostics) {
        if (IsResourceFork(reader.Name)) return;
        if (!TryNormalize(reader.Name, reader.IsDirectory, options.MaxDirectoryDepth, out string path) || path.Length == 0 && !reader.IsDirectory) {
            diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_PATH_UNSAFE",
                "An archive member was skipped because its path is empty or leaves the archive root."));
            return;
        }
        if (path.Length == 0) return;
        if (reader.IsDirectory) { _directories.Add(path); return; }
        if (!reader.IsFile) {
            diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_MEMBER_UNSUPPORTED",
                "Links and special files in the archive were skipped."));
            return;
        }
        if (reader.Size > options.MaxArchiveEntryBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes), reader.Size, options.MaxArchiveEntryBytes);
        }
        long offset = _end;
        latest.TryGetValue(path, out ZimbraArchiveItem? item);
        // A document can itself be named "x.meta"; its own description comes first and claims the path.
        bool isDescribedContent = item is { HasMeta: true, HasContent: false };
        if (!isDescribedContent && path.EndsWith(MetaSuffix, StringComparison.OrdinalIgnoreCase)) {
            byte[] bytes = reader.ReadContent(options.MaxDecodedPropertyBytes, nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes));
            string target = path.Substring(0, path.Length - MetaSuffix.Length);
            ZimbraItemMetadata? metadata = target.Length == 0 || target.EndsWith("/", StringComparison.Ordinal) ? null : ZimbraItemMetadata.TryParse(bytes);
            if (metadata == null) {
                diagnostics.Add(EmailDiagnostic.CatalogOmission("EMAIL_STORE_ZIMBRA_METADATA_INVALID",
                    "An item description could not be read.", path));
                return;
            }
            // A contact and a folder can share one path, so a second description starts another item.
            if (!latest.TryGetValue(target, out item) || item.HasMeta) item = Add(target, latest, options);
            Content.Position = offset;
            Content.Write(bytes, 0, bytes.Length);
            _end += bytes.Length;
            item.SetMetadata(metadata, offset, bytes.Length, options.MaxPropertiesPerItem);
            return;
        }
        if (item == null || item.HasContent) item = Add(path, latest, options);
        Content.Position = offset;
        reader.CopyContent(Content);
        _end += reader.Size;
        item.SetContent(offset, reader.Size, reader.Mode, reader.Seconds);
    }

    private ZimbraArchiveItem Add(string path, Dictionary<string, ZimbraArchiveItem> latest, EmailStoreReaderOptions options) {
        // Folders, tags and documents count too: the bound covers everything the index keeps.
        long maximum = (long)options.MaxItems + options.MaxFolders;
        if (_items.Count >= maximum) throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxItems), _items.Count + 1L, maximum);
        var item = new ZimbraArchiveItem(path);
        _items.Add(item);
        latest[path] = item;
        return item;
    }

    private static bool TryNormalize(string name, bool isDirectory, int maximumDepth, out string path) {
        path = string.Empty;
        // The last segment of a file is its own name and not a level.
        long names = isDirectory ? 0 : 1;
        var segments = new List<string>();
        foreach (string segment in name.Split('/')) {
            if (segment.Length == 0 || segment == ".") continue;
            if (segment == "..") return false;
            segments.Add(segment);
            if (segments.Count > maximumDepth + names) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDirectoryDepth), segments.Count - names, maximumDepth);
            }
        }
        path = string.Join("/", segments);
        return true;
    }

    internal static bool IsMailItemName(string name) => name.EndsWith(".eml", StringComparison.OrdinalIgnoreCase) ||
        name.EndsWith(".vcf", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".ics", StringComparison.OrdinalIgnoreCase);

    /// <summary>macOS adds these when an export is unpacked and packed again.</summary>
    private static bool IsResourceFork(string name) => name.StartsWith("__MACOSX/", StringComparison.Ordinal) ||
        name.StartsWith("._", StringComparison.Ordinal) || name.IndexOf("/._", StringComparison.Ordinal) >= 0;

    /// <summary>A stream may return fewer bytes than asked for before its end.</summary>
    private static int Fill(Stream stream, byte[] buffer) {
        int count = 0;
        for (int read; count < buffer.Length && (read = stream.Read(buffer, count, buffer.Length - count)) > 0;) count += read;
        return count;
    }

    private static bool IsGzip(byte[] header, int count) => count >= 3 && header[0] == 0x1F && header[1] == 0x8B && header[2] == 8;
}
