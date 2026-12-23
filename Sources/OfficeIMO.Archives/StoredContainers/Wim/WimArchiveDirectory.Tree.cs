using System.Text;

namespace OfficeIMO.Archives;

internal sealed partial class WimArchiveDirectory {
    private const int EntryHeader = 102, StreamHeader = 38, MaximumReparseData = 16384;
    private const uint DirectoryAttribute = 0x10, ReparseAttribute = 0x400, EncryptedAttribute = 0x4000, UnixAttribute = 0x8000;
    private const uint MountPointTag = 0xA0000003, SymbolicLinkTag = 0xA000000C;

    /// <summary>A directory entry with the resource of its unnamed stream and its named streams.</summary>
    private readonly record struct Entry(string Name, uint Attributes, long Children, long Created, long Accessed, long Modified,
        WimHash Content, uint ReparseTag, ulong LinkId, List<(string Name, WimHash Content)>? Streams, long Source) {
        internal bool IsDirectory => (Attributes & DirectoryAttribute) != 0;
        // 7-Zip keeps a Unix mode in the high word, marked by an attribute bit. Its symbolic links hold a UTF-8 target.
        internal uint UnixType => (Attributes & UnixAttribute) != 0 ? Attributes >> 16 & 0xF000 : 0;
        internal bool IsReparse => (Attributes & ReparseAttribute) != 0;
        internal bool IsLink => IsReparse ? ReparseTag is MountPointTag or SymbolicLinkTag : UnixType == 0xA000;
    }

    private void ReadImage(int image, string prefix) {
        WimResource resource = _images[image];
        byte[] data = ReadSmall(resource, out int length);
        if (length < 8) throw _index.Corrupt(resource.Offset, "a security data block");
        // The root entry follows the security descriptors, which are skipped, on an eight-byte boundary.
        long position = Math.Max(8, Align(ArchiveLittleEndian.Read32(data, 0)));
        if (ReadEntry(data, length, ref position, resource.Offset, root: true) is not { IsDirectory: true } root)
            throw _index.Corrupt(resource.Offset, "a root directory");
        if (prefix.Length != 0) {
            ArchiveLimits.Check(prefix.Length, _index.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
            Add(prefix, ArchiveEntryKind.Directory, root, null);
        }
        AddStreams(prefix, root);

        var visited = new HashSet<long>();
        var links = new Dictionary<ulong, (string Path, WimHash Content)>();
        var pending = new Stack<(long Children, string Path, int Depth)>();
        if (root.Children != 0) pending.Push((root.Children, prefix, prefix.Length == 0 ? 0 : 1));
        var directories = new List<(long, string, int)>();
        while (pending.Count != 0) {
            var (children, parent, depth) = pending.Pop();
            if (!visited.Add(children)) throw _index.Corrupt(resource.Offset, "a directory hierarchy without repeated or cyclic entries");
            directories.Clear();
            position = children;
            while (ReadEntry(data, length, ref position, resource.Offset, root: false) is { } entry) {
                _token.ThrowIfCancellationRequested();
                ArchiveLimits.Check(depth + 1L, _index.PathDepth, nameof(ArchiveReaderOptions.MaxPathDepth));
                ArchiveLimits.Check(parent.Length + (long)entry.Name.Length + (entry.IsDirectory && !entry.IsLink ? 1 : 0), _index.PathLength,
                    nameof(ArchiveReaderOptions.MaxPathLength));
                string path = parent + entry.Name;
                if (entry.IsLink) {
                    // A link is reported with its target; nothing below it belongs to the image.
                    Add(path, ArchiveEntryKind.SymbolicLink, entry, ReadLinkTarget(entry));
                } else if (entry.IsDirectory) {
                    // A folder with another kind of reparse data is more than a directory. What it holds is still listed.
                    if (entry.IsReparse) Add(path, ArchiveEntryKind.Special, entry, null);
                    else Add(path + "/", ArchiveEntryKind.Directory, entry, null);
                    if (entry.Children != 0) directories.Add((entry.Children, path + "/", depth + 1));
                } else if (entry.IsReparse || entry.UnixType is not (0 or 0x8000)) {
                    Add(path, ArchiveEntryKind.Special, entry, null);
                } else if (entry.LinkId != 0 && links.TryGetValue(entry.LinkId, out var first) && first.Content == entry.Content) {
                    // The first name of the file already carries its content and named streams.
                    Add(path, ArchiveEntryKind.HardLink, entry, first.Path);
                    continue;
                } else {
                    if (entry.LinkId != 0 && !links.ContainsKey(entry.LinkId)) links.Add(entry.LinkId, (path, entry.Content));
                    Add(path, ArchiveEntryKind.File, entry, null);
                }
                AddStreams(path, entry);
            }
            // Visit subdirectories in directory order after their siblings.
            for (int i = directories.Count - 1; i >= 0; i--) pending.Push(directories[i]);
        }
    }

    /// <summary>Reads the entry at <paramref name="position"/> and moves past it and its streams. Returns null at the zero
    /// length that ends a directory.</summary>
    private Entry? ReadEntry(byte[] data, int length, ref long position, long source, bool root) {
        if (position < 0 || position > length - 8) throw _index.Corrupt(source, "a directory entry within the metadata");
        int start = (int)position;
        source += start;
        ulong size = ArchiveLittleEndian.Read64(data, start);
        if (size == 0) return null;
        if (size < EntryHeader || size > (ulong)(length - start)) throw _index.Corrupt(source, "a complete directory entry");
        uint attributes = ArchiveLittleEndian.Read32(data, start + 8);
        string name = ReadName(data, start + 100, start + EntryHeader, (int)size - EntryHeader, source);
        if (!root && (name.Length == 0 || name is "." or ".." || name.IndexOfAny(new[] { '\0', '/', '\\' }) >= 0))
            throw _index.Corrupt(source + EntryHeader, "one path component without NUL or path separators");

        WimHash content = WimHash.Read(data, start + 64);
        List<(string, WimHash)>? streams = null;
        position = Align(start + (long)size);
        for (int remaining = ArchiveLittleEndian.Read16(data, start + 96); remaining > 0; remaining--) {
            if (position > length - StreamHeader) throw _index.Corrupt(source, "a complete stream entry");
            int stream = (int)position;
            size = ArchiveLittleEndian.Read64(data, stream);
            if (size < StreamHeader || size > (ulong)(length - stream)) throw _index.Corrupt(source, "a complete stream entry");
            string streamName = ReadName(data, stream + 36, stream + StreamHeader, (int)size - StreamHeader, source);
            WimHash hash = WimHash.Read(data, stream + 16);
            if (streamName.Length != 0) (streams ??= new()).Add((streamName, hash));
            // An unnamed stream entry carries the content when the directory entry itself does not.
            else if (content.IsZero) content = hash;
            position = Align(stream + (long)size);
        }
        bool reparse = (attributes & ReparseAttribute) != 0;
        return new Entry(name, attributes, (long)ArchiveLittleEndian.Read64(data, start + 16),
            (long)ArchiveLittleEndian.Read64(data, start + 40), (long)ArchiveLittleEndian.Read64(data, start + 48),
            (long)ArchiveLittleEndian.Read64(data, start + 56), content,
            reparse ? ArchiveLittleEndian.Read32(data, start + 88) : 0,
            reparse ? 0 : ArchiveLittleEndian.Read64(data, start + 88), streams, source);
    }

    private string ReadName(byte[] data, int lengthOffset, int start, int available, long source) {
        int length = ArchiveLittleEndian.Read16(data, lengthOffset);
        if (length > available || (length & 1) != 0) throw _index.Corrupt(source, "a complete UTF-16 name");
        return Encoding.Unicode.GetString(data, start, length);
    }

    private static long Align(long position) => (position + 7) & ~7L;

    private WimResource? Resource(WimHash hash, long source) => hash.IsZero ? null
        : _resources.TryGetValue(hash, out var resource) ? resource
        : throw _index.Corrupt(source, "a lookup table entry for the file's checksum");

    /// <summary>Reports named streams as "path:stream", marked as data associated with their file.</summary>
    private void AddStreams(string path, Entry entry) {
        if (entry.Streams == null) return;
        foreach (var (name, content) in entry.Streams) {
            string file = path.TrimEnd('/');
            ArchiveLimits.Check(file.Length + 1L + name.Length, _index.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
            Add(file + ":" + name, ArchiveEntryKind.File, entry with { Content = content }, null, associated: true);
        }
    }

    private void Add(string path, ArchiveEntryKind kind, Entry entry, string? target, bool associated = false) {
        WimResource? content = kind == ArchiveEntryKind.File ? Resource(entry.Content, entry.Source) : null;
        ArchiveInspectionDiagnostic? diagnostic = null;
        if (kind is not (ArchiveEntryKind.File or ArchiveEntryKind.Directory))
            diagnostic = new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        else if (kind == ArchiveEntryKind.File && (entry.Attributes & EncryptedAttribute) != 0)
            diagnostic = new ArchiveInspectionDiagnostic("WIM_ENCRYPTED", "Files encrypted by Windows (EFS) are unsupported.");
        _index.AddMember(new ArchiveEntry(_payloads.Count, path, null, path, content?.Size ?? 0, null, null, null,
            content?.Compressed == true ? _reader.Compression : ArchiveCompression.Stored, null, null, null, null, null, null, diagnostic,
            compressedLength: content?.PackedSize ?? 0, lastWriteTime: Time(entry.Modified), kind: kind, linkTarget: target,
            unixMode: (entry.Attributes & UnixAttribute) != 0 ? (int)(entry.Attributes >> 16) & 0xFFF : null) {
            CreationTime = Time(entry.Created),
            LastAccessTime = Time(entry.Accessed),
            IsAssociatedFile = associated,
            LinkTargetIsDirectory = kind == ArchiveEntryKind.SymbolicLink && entry.IsDirectory,
            LinkKind = kind switch {
                ArchiveEntryKind.HardLink => ArchiveLinkKind.HardLink,
                ArchiveEntryKind.SymbolicLink => !entry.IsReparse ? ArchiveLinkKind.SymbolicLink
                    : entry.ReparseTag == MountPointTag ? ArchiveLinkKind.WindowsJunction : ArchiveLinkKind.WindowsSymbolicLink,
                _ => null
            }
        });
        _payloads.Add(content);
    }

    /// <summary>Reads a link's target from its reparse data ([MS-FSCC] 2.1.2.4 and 2.1.2.5), charged as metadata.</summary>
    private string ReadLinkTarget(Entry entry) {
        WimResource? resource = Resource(entry.Content, entry.Source);
        int names = !entry.IsReparse ? 1 : entry.ReparseTag == SymbolicLinkTag ? 12 : 8;
        if (resource == null || resource.Size < names || resource.Size > MaximumReparseData)
            throw _index.Corrupt(entry.Source, "link data of at most 16 KiB");
        byte[] data = ReadSmall(resource, out int length);
        // The substitute name is where the link leads. The print name is only for display.
        string target = entry.IsReparse ? Win32Path(Name(0)) : Encoding.UTF8.GetString(data, 0, length);
        return target.Length == 0 || target.IndexOf('\0') >= 0 ? throw _index.Corrupt(resource.Offset, "a link target") : target;

        string Name(int field) {
            int offset = names + ArchiveLittleEndian.Read16(data, field), count = ArchiveLittleEndian.Read16(data, field + 2);
            if ((count & 1) != 0 || offset + count > length) throw _index.Corrupt(resource.Offset, "a link target within its reparse data");
            return Encoding.Unicode.GetString(data, offset, count);
        }
    }

    /// <summary>The Win32 form of a substitute name, which is an NT path when the target is absolute.</summary>
    private static string Win32Path(string name) {
        if (!name.StartsWith(@"\??\", StringComparison.Ordinal)) return name;
        string path = name.Substring(4);
        if (path.Length == 0 || path.Equals(@"UNC\", StringComparison.OrdinalIgnoreCase)) return string.Empty;
        if (path.StartsWith(@"UNC\", StringComparison.OrdinalIgnoreCase)) return @"\\" + path.Substring(4);
        // Other device names, such as a volume, need the prefix to stay absolute.
        return path.Length > 1 && path[1] == ':' ? path : @"\\?\" + path;
    }

    /// <summary>Converts a FILETIME. Zero means that no time was recorded.</summary>
    private static DateTimeOffset? Time(long value) =>
        value <= 0 || value > DateTime.MaxValue.Ticks - 504911232000000000L ? null : new DateTimeOffset(value + 504911232000000000L, TimeSpan.Zero);
}
