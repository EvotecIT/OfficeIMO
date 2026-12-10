using System.Text;

namespace OfficeIMO.Archives;

internal sealed partial class UdfArchiveDirectory {
    /// <summary>A file entry or extended file entry (ECMA-167 4/14.9 and 4/14.17).</summary>
    private sealed class FileEntry {
        internal byte FileType { get; init; }
        internal ushort Flags { get; init; }
        internal uint UserId { get; init; }
        internal uint GroupId { get; init; }
        internal uint Permissions { get; init; }
        internal ushort LinkCount { get; init; }
        internal long Length { get; init; }
        internal DateTimeOffset? Accessed { get; init; }
        internal DateTimeOffset? Modified { get; init; }
        internal DateTimeOffset? Created { get; init; }
        internal DateTimeOffset? AttributesChanged { get; init; }
        internal long Offset { get; init; }
        internal List<(long Offset, long Length)> Extents { get; } = new();
        internal long RecordedBytes => Extents.Where(extent => extent.Offset >= 0).Sum(extent => extent.Length);
    }

    private List<(ArchiveEntry Entry, IReadOnlyList<(long Offset, long Length)> Extents)> ReadTree(UdfLongAddress fileSetAddress) {
        byte[] fileSet = ReadBlock(fileSetAddress, 256, 0);
        UdfLongAddress root = UdfLongAddress.Read(fileSet, 400);
        FileEntry rootEntry = ReadFileEntry(root, 0);
        if (rootEntry.FileType != 4) throw Corrupt(rootEntry.Offset, "a root directory file entry");

        var members = new List<(ArchiveEntry, IReadOnlyList<(long, long)>)>();
        var directories = new HashSet<long> { rootEntry.Offset };
        var files = new Dictionary<long, string>();
        var pending = new Stack<(FileEntry Directory, string Path, int Depth)>();
        pending.Push((rootEntry, string.Empty, 0));
        while (pending.Count != 0) {
            _token.ThrowIfCancellationRequested();
            var (directory, parent, depth) = pending.Pop();
            var children = new List<(FileEntry Entry, string Path, int Depth)>();
            foreach (var (name, address, isDirectory, source) in ReadIdentifiers(directory)) {
                _token.ThrowIfCancellationRequested();
                ArchiveLimits.Check(depth + 1L, _index.PathDepth, nameof(ArchiveReaderOptions.MaxPathDepth));
                ArchiveLimits.Check(members.Count + 1L, _index.EntryLimit, nameof(ArchiveReaderOptions.MaxEntryCount));
                FileEntry entry = ReadFileEntry(address, source);
                if (isDirectory != (entry.FileType == 4)) throw Corrupt(source, "a directory flag matching the file entry type");
                ArchiveLimits.Check(parent.Length + (long)name.Length + (isDirectory ? 1 : 0), _index.PathLength,
                    nameof(ArchiveReaderOptions.MaxPathLength));
                string path = parent + name;
                if (isDirectory) {
                    if (!directories.Add(entry.Offset)) throw Corrupt(source, "a directory hierarchy without repeated or cyclic entries");
                    members.Add(CreateMember(members.Count, path + "/", ArchiveEntryKind.Directory, entry, null));
                    children.Add((entry, path + "/", depth + 1));
                    continue;
                }
                ArchiveEntryKind kind = entry.FileType switch {
                    5 => ArchiveEntryKind.File,
                    12 => ArchiveEntryKind.SymbolicLink,
                    6 or 7 or 9 or 10 => ArchiveEntryKind.Special,
                    _ => throw Corrupt(entry.Offset + 27, "a file, directory, symbolic link or special file type")
                };
                string? link = kind == ArchiveEntryKind.SymbolicLink ? ReadSymbolicLink(entry) : null;
                if (kind == ArchiveEntryKind.File) {
                    if (files.TryGetValue(entry.Offset, out string? first)) {
                        kind = ArchiveEntryKind.HardLink;
                        link = first;
                    } else {
                        files.Add(entry.Offset, path);
                    }
                }
                members.Add(CreateMember(members.Count, path, kind, entry, link));
            }
            // Visit subdirectories in directory order after their siblings.
            for (int i = children.Count - 1; i >= 0; i--) pending.Push(children[i]);
        }
        return members;
    }

    private (ArchiveEntry, IReadOnlyList<(long, long)>) CreateMember(int ordinal, string path, ArchiveEntryKind kind,
        FileEntry entry, string? link) {
        long length = kind == ArchiveEntryKind.File ? entry.Length : 0;
        ArchiveInspectionDiagnostic? diagnostic = kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
            : new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        int mode = (int)(((entry.Permissions >> 10) & 7) << 6 | ((entry.Permissions >> 5) & 7) << 3 | (entry.Permissions & 7));
        if ((entry.Flags & 0x40) != 0) mode |= 0x800;
        if ((entry.Flags & 0x80) != 0) mode |= 0x400;
        if ((entry.Flags & 0x100) != 0) mode |= 0x200;
        var archiveEntry = new ArchiveEntry(ordinal, path, null, path, length, null, null, null, ArchiveCompression.Stored,
            null, null, null, null, null, null, diagnostic, compressedLength: kind == ArchiveEntryKind.File ? entry.RecordedBytes : 0,
            lastWriteTime: entry.Modified, kind: kind, linkTarget: link, unixMode: mode) {
            Owner = entry.UserId == uint.MaxValue && entry.GroupId == uint.MaxValue ? null
                : new ArchiveOwner(null, null, entry.UserId == uint.MaxValue ? null : entry.UserId, entry.GroupId == uint.MaxValue ? null : entry.GroupId),
            UnixLinkCount = entry.LinkCount,
            CreationTime = entry.Created,
            LastAccessTime = entry.Accessed,
            LastAttributeChangeTime = entry.AttributesChanged,
            LinkKind = kind == ArchiveEntryKind.SymbolicLink ? ArchiveLinkKind.SymbolicLink
                : kind == ArchiveEntryKind.HardLink ? ArchiveLinkKind.HardLink : null
        };
        return (archiveEntry, length == 0 ? Array.Empty<(long, long)>() : entry.Extents);
    }

    private FileEntry ReadFileEntry(UdfLongAddress address, long source) {
        long offset = Address(address.Partition, address.Block, 1, source);
        var data = new byte[_blockSize];
        Fill(offset, data, data.Length);
        ushort tag = Tag(data, 0, data.Length, address.Block, offset);
        bool extended = tag == 266;
        if (tag != 261 && !extended) throw Corrupt(offset, "a file entry or extended file entry");
        if (U16(data, 20) != 4) throw new NotSupportedException("UDF ICB strategies other than 4 are unsupported.");
        // An extended file entry names its stream directory at byte 152 (ECMA-167 4/14.17.19).
        if (extended && U32(data, 152) != 0) throw new NotSupportedException("UDF named streams are unsupported.");
        int header = extended ? 216 : 176;
        uint extendedAttributes = U32(data, extended ? 208 : 168), descriptors = U32(data, extended ? 212 : 172);
        if (extendedAttributes > (uint)(_blockSize - header) || descriptors > (uint)(_blockSize - header) - extendedAttributes)
            throw Corrupt(offset + header - 8, "extended attributes and allocation descriptors within the file entry");
        ulong length = U64(data, 56);
        if (length > long.MaxValue) throw Corrupt(offset + 56, "a representable information length");
        var entry = new FileEntry {
            FileType = data[27], Flags = U16(data, 34), UserId = U32(data, 36), GroupId = U32(data, 40), Permissions = U32(data, 44),
            LinkCount = U16(data, 48), Length = (long)length, Offset = offset,
            Accessed = Time(data, extended ? 80 : 72, offset), Modified = Time(data, extended ? 92 : 84, offset),
            Created = extended ? Time(data, 104, offset) : null, AttributesChanged = Time(data, extended ? 116 : 96, offset)
        };
        int start = header + (int)extendedAttributes;
        ReadAllocation(entry, data, start, (int)descriptors, address.Partition, offset);
        return entry;
    }

    private void ReadAllocation(FileEntry entry, byte[] data, int start, int count, ushort partition, long offset) {
        int form = entry.Flags & 7;
        if (form == 3) {
            if (entry.Length > count) throw Corrupt(offset + start, "embedded data covering the information length");
            if (entry.Length > 0) entry.Extents.Add((offset + start, entry.Length));
            return;
        }
        if (form == 2) throw new NotSupportedException("UDF extended allocation descriptors are unsupported.");
        if (form != 0 && form != 1) throw Corrupt(offset + 34, "a short, long or embedded allocation descriptor form");
        int size = form == 0 ? 8 : 16;
        long remaining = entry.Length;
        var visited = new HashSet<long>();
        for (int position = start, end = start + count; position + size <= end;) {
            _token.ThrowIfCancellationRequested();
            uint raw = U32(data, position);
            uint block = U32(data, position + 4);
            ushort reference = form == 0 ? partition : U16(data, position + 8);
            long source = offset + position;
            position += size;
            uint length = raw & 0x3FFFFFFF;
            int type = (int)(raw >> 30);
            if (length == 0) break;
            if (type == 3) {
                // The rest of the descriptors continue in an allocation extent descriptor (ECMA-167 4/14.5).
                long next = Address(reference, block, 1, source);
                if (!visited.Add(next)) throw Corrupt(source, "an allocation extent chain without loops");
                data = new byte[_blockSize];
                Fill(next, data, data.Length);
                if (Tag(data, 0, data.Length, block, next) != 258) throw Corrupt(next, "an allocation extent descriptor");
                uint nested = U32(data, 20);
                if (nested > (uint)(_blockSize - 24)) throw Corrupt(next + 20, "allocation descriptors within their extent");
                offset = next; position = 24; end = 24 + (int)nested; partition = reference;
                continue;
            }
            if (remaining == 0) continue;
            long used = Math.Min(length, remaining);
            if (type == 0) {
                long at = Address(reference, block, (length + _blockSize - 1) / _blockSize, source);
                entry.Extents.Add((at, used));
            } else {
                entry.Extents.Add((-1, used));
            }
            _index.ChargeMetadata(16);
            remaining -= used;
        }
        if (remaining != 0) throw Corrupt(offset + start, "allocation descriptors covering the information length");
    }

    /// <summary>Reads a small file's content (directories and symbolic links) into memory, charged as metadata.</summary>
    private byte[] ReadContent(FileEntry entry) {
        if (entry.Length > int.MaxValue) throw Corrupt(entry.Offset + 56, "a directory or link no larger than 2 GiB");
        // Admit the declared length before allocating for it.
        _index.ChargeMetadata(entry.Length);
        _index.ChargeWork(entry.Length);
        var content = new byte[entry.Length];
        int written = 0;
        foreach (var (offset, length) in entry.Extents) {
            if (offset >= 0) {
                _index.CheckSpan(offset, length);
                _index.Position = offset;
                var part = new byte[length];
                _index.Fill(part, part.Length, _token);
                Buffer.BlockCopy(part, 0, content, written, part.Length);
            }
            written += (int)length;
        }
        return content;
    }

    private IEnumerable<(string Name, UdfLongAddress Address, bool Directory, long Source)> ReadIdentifiers(FileEntry directory) {
        byte[] data = ReadContent(directory);
        long source = directory.Extents.Count == 0 ? directory.Offset : directory.Extents[0].Offset;
        var names = new HashSet<string>(StringComparer.Ordinal);
        for (int position = 0; position < data.Length;) {
            _token.ThrowIfCancellationRequested();
            if (data.Length - position < 38) throw Corrupt(source + position, "a complete file identifier descriptor");
            int nameLength = data[position + 19], implementation = U16(data, position + 36);
            int size = 38 + implementation + nameLength;
            if (size > data.Length - position) throw Corrupt(source + position, "a file identifier within its directory");
            // Writers may include the padding to the next four-byte boundary in the descriptor CRC.
            int padded = Math.Min((size + 3) & ~3, data.Length - position);
            if (Tag(data, position, padded, null, source + position) != 257) throw Corrupt(source + position, "a file identifier descriptor");
            byte characteristics = data[position + 18];
            var address = UdfLongAddress.Read(data, position + 20);
            int nameStart = position + 38 + implementation;
            position += (size + 3) & ~3;
            if ((characteristics & 0x0C) != 0) continue;
            string name = DecodeName(data, nameStart, nameLength, source + nameStart);
            if (!names.Add(name)) throw Corrupt(source + nameStart, "unique names within a directory");
            yield return (name, address, (characteristics & 2) != 0, source + nameStart);
        }
    }

    /// <summary>Decodes an OSTA CS0 d-string: compression ID 8 stores one byte per character, 16 stores UTF-16BE.</summary>
    private static string DecodeName(byte[] data, int start, int length, long offset) {
        if (length < 2) throw Corrupt(offset, "a nonempty file identifier");
        int compression = data[start];
        string name;
        if (compression == 8) {
            var chars = new char[length - 1];
            for (int i = 0; i < chars.Length; i++) chars[i] = (char)data[start + 1 + i];
            name = new string(chars);
        } else if (compression == 16) {
            if ((length - 1) % 2 != 0) throw Corrupt(offset, "a complete UTF-16 file identifier");
            name = Encoding.BigEndianUnicode.GetString(data, start + 1, length - 1);
        } else {
            throw Corrupt(offset, "an OSTA CS0 compression ID of 8 or 16");
        }
        if (name is "." or ".." || name.IndexOfAny(new[] { '\0', '/', '\\' }) >= 0)
            throw Corrupt(offset, "one path component without NUL or path separators");
        return name;
    }

    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    /// <summary>Joins a symbolic link's path components (ECMA-167 4/14.16). The macOS writer stores the POSIX path as
    /// UTF-8 text instead, which is accepted when the content is not a valid component list.</summary>
    private string ReadSymbolicLink(FileEntry entry) {
        byte[] data = ReadContent(entry);
        if (TryReadComponents(data, out string? target)) return target!;
        try {
            string text = StrictUtf8.GetString(data);
            if (text.Length > 0 && text.IndexOf('\0') < 0) return text;
        } catch (DecoderFallbackException) {
        }
        throw Corrupt(entry.Offset, "symbolic link path components");
    }

    private static bool TryReadComponents(byte[] data, out string? target) {
        target = null;
        var parts = new List<string>();
        bool absolute = false;
        if (data.Length == 0) return false;
        for (int position = 0; position < data.Length;) {
            if (data.Length - position < 4) return false;
            int type = data[position], length = data[position + 1];
            if (length > data.Length - position - 4) return false;
            switch (type) {
                case 1 or 2: absolute = true; parts.Clear(); break;
                case 3: parts.Add(".."); break;
                case 4: parts.Add("."); break;
                case 5:
                    try { parts.Add(DecodeName(data, position + 4, length, 0)); } catch (ArchiveCorruptionException) { return false; }
                    break;
                default: return false;
            }
            position += 4 + length;
        }
        target = (absolute ? "/" : string.Empty) + string.Join("/", parts);
        return true;
    }

    /// <summary>Reads an ECMA-167 timestamp (1/7.3). Local times keep their declared offset; others are UTC.</summary>
    private static DateTimeOffset? Time(byte[] data, int start, long offset) {
        bool empty = true;
        for (int i = 0; i < 12; i++) empty &= data[start + i] == 0;
        if (empty) return null;
        ushort zone = U16(data, start);
        int minutes = (zone & 0x0FFF) >= 0x800 ? (zone & 0x0FFF) - 0x1000 : zone & 0x0FFF;
        if (zone >> 12 != 1 || minutes == -2047) minutes = 0;
        int year = (short)U16(data, start + 2);
        int centiseconds = data[start + 9], hundreds = data[start + 10], micro = data[start + 11];
        if (minutes is < -14 * 60 or > 14 * 60 || centiseconds > 99 || hundreds > 99 || micro > 99)
            throw Corrupt(offset + start, "a valid UDF timestamp");
        try {
            return new DateTimeOffset(year, data[start + 4], data[start + 5], data[start + 6], data[start + 7], data[start + 8],
                TimeSpan.FromMinutes(minutes)).AddTicks(centiseconds * 100_000L + hundreds * 1_000L + micro * 10L);
        } catch (ArgumentException error) {
            throw new ArchiveCorruptionException(FormatName, offset + start, "a valid UDF timestamp", error);
        }
    }
}
