using System.Globalization;
using System.Text;
#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics;
#endif
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>The kind of an archive member.</summary>
public enum ArchiveEntryKind {
    /// <summary>A regular file with content.</summary>
    File,
    /// <summary>A directory record.</summary>
    Directory,
    /// <summary>A symbolic link. Its target is metadata only; extraction never creates links.</summary>
    SymbolicLink,
    /// <summary>A hard link to another archived member. Extraction never creates links.</summary>
    HardLink,
    /// <summary>A character device, block device or FIFO record. Extraction never creates these.</summary>
    Special
}

/// <summary>One TAR member's metadata, as authored. Listing never writes files, so names are not path-validated here.</summary>
internal sealed class TarArchiveEntry {
    internal TarArchiveEntry(int ordinal, string name, ArchiveEntryKind kind, long length, string? linkTarget,
        DateTimeOffset? lastWriteTime, int mode, long dataOffset, long bodySize, TarSparseMap? sparse,
        byte[]? extensions) {
        Ordinal = ordinal; Name = name; Kind = kind; Length = length; LinkTarget = linkTarget;
        LastWriteTime = lastWriteTime; Mode = mode; _dataOffset = dataOffset; BodySize = bodySize; _sparse = sparse;
        Extensions = extensions;
    }
    /// <summary>Zero-based position among the archive's members, excluding extended headers.</summary>
    public int Ordinal { get; }
    /// <summary>The effective member name after pax, GNU long-name and ustar prefix resolution, without a trailing '/'.</summary>
    public string Name { get; }
    /// <summary>The member kind.</summary>
    public ArchiveEntryKind Kind { get; }
    /// <summary>Content bytes for files; zero for other kinds.</summary>
    public long Length { get; }
    /// <summary>The authored link target for symbolic and hard links; null otherwise. It is never resolved.</summary>
    public string? LinkTarget { get; }
    /// <summary>The recorded owner and group, or null when the header names none.</summary>
    internal ArchiveOwner? Owner { get; set; }
    /// <summary>The member modification time, or null when it falls outside the representable range.</summary>
    public DateTimeOffset? LastWriteTime { get; }
    /// <summary>The Unix permission bits (for example 0644), without the file type.</summary>
    public int Mode { get; }
    /// <summary>The member's own pax records that no reader field interprets, such as extended attributes, as stored
    /// bytes; null when it has none.</summary>
    internal byte[]? Extensions { get; }
    private readonly long _dataOffset;
    internal long DataOffset => _dataOffset;
    internal bool IsSparse => _sparse != null;
    /// <summary>The digest that a Debian package declares for the content, checked by <see cref="OpenPayload"/>.</summary>
    internal LinuxPackages.PackageHash? Digest { get; set; }
    private readonly TarSparseMap? _sparse;
    internal long BodySize { get; }
    internal long ReadExpansion(bool staged) => staged ? Length - (_sparse?.StoredBytes ?? Length) : Length;

    internal Stream OpenPayload(Stream source, CancellationToken token) {
        Stream payload = _sparse != null
            ? _sparse.Open(source, _dataOffset, token)
            : new SeekableReadWindowStream(source, _dataOffset, Length, cancellationToken: token);
        return Digest == null ? payload : LinuxPackages.PackageHashReadStream.Create(payload, Digest, Length, Name);
    }
}

/// <summary>One pax record kept as stored. The key maps each byte to one character, so any key survives a round trip.</summary>
internal readonly struct TarPaxRecord {
    internal TarPaxRecord(string key, byte[] value) { Key = key; Value = value; }
    internal string Key { get; }
    internal byte[] Value { get; }
}

/// <summary>Parses POSIX ustar, pax (x/g), GNU (L/K/S, base-256 numbers) and v7 headers from a seekable TAR stream.</summary>
internal static class TarArchiveContent {
    private const int Block = 512;
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    internal static bool IsHeader(byte[] block, int length) {
        if (length < Block) return false;
        if (!TryParseOctal(block, 148, 8, out long stored)) return false;
        if (!ChecksumMatches(block, stored)) return false;
        bool ustar = block[257] == 'u' && block[258] == 's' && block[259] == 't' && block[260] == 'a' && block[261] == 'r';
        return ustar || block[0] != 0;
    }

    internal static bool IsZeroBlock(byte[] block, int offset = 0) {
        for (int index = 0; index < Block; index++) if (block[offset + index] != 0) return false;
        return true;
    }

    internal static bool MayBeEmptyArchive(Stream source, byte[] head, int length) =>
        length >= 1024 && source.Length % Block == 0 && IsZeroBlock(head) && IsZeroBlock(head, Block);

    // A zero prefix is ambiguous until all remaining blocks have been checked.
    internal static bool IsEmptyArchive(Stream source, byte[] head, int length, CancellationToken token) {
        if (!MayBeEmptyArchive(source, head, length)) return false;
        source.Position = 1024;
        var buffer = new byte[81920];
        while (source.Position < source.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, buffer.Length);
            token.ThrowIfCancellationRequested();
            if (read == 0) return false;
            for (int i = 0; i < read; i++)
                if (buffer[i] != 0) return false;
        }
        return true;
    }

    /// <summary>Reads every member header, validating checksums, numeric fields, extended headers and that each member's
    /// content lies inside the input. Content is not read.</summary>
    internal static List<TarArchiveEntry> ReadDirectory(Stream source, ArchiveLimits limits, CancellationToken token,
        bool checkEntrySize = true) {
        var entries = new List<TarArchiveEntry>();
        var reader = new TarHeaderReader(source, limits, checkEntrySize);
        while (reader.Next(token) is { } entry) entries.Add(entry);
        return entries;
    }

    /// <summary>Reads TAR member headers one at a time, from a seekable stream or from a <see cref="ArchiveForwardStream"/>.
    /// On a forward-only source the member bodies are passed over as the next header is read, sparse members are refused,
    /// and truncation is found when the missing bytes are reached rather than up front.</summary>
    internal sealed class TarHeaderReader {
        private readonly Stream _source;
        private readonly ArchiveForwardStream? _forward;
        private readonly ArchiveLimits _limits;
        private readonly bool _checkEntrySize;
        private readonly byte[] _block = new byte[Block];
        private readonly Dictionary<string, string> _global = new(StringComparer.Ordinal);
        private Dictionary<string, string>? _local;
        private List<KeyValuePair<string, string>>? _sparseRecords;
        private MemoryStream? _extensions;
        private string? _longName, _longLink;
        private ArchiveOwner? _owner;
        // The last header's id fields and its magic and name fields, with the owner they gave. All zeros give none.
        private readonly byte[] _ownerFields = new byte[88];
        private ArchiveOwner? _fieldOwner;
        private long _metadata, _position, _bodyEnd;
        private readonly long _length;
        private int _count;
        private bool _done;

        // count and metadata carry an earlier reader's headers and extended-header bytes of the same archive toward
        // MaxEntryCount and MaxMetadataBytes; ordinals continue from count.
        internal TarHeaderReader(Stream source, ArchiveLimits limits, bool checkEntrySize = true, int count = 0, long metadata = 0) {
            _source = source; _limits = limits; _checkEntrySize = checkEntrySize; _count = count; _metadata = metadata;
            _forward = source as ArchiveForwardStream;
            if (_forward == null) {
                _length = source.Length;
                source.Position = 0;
            } else {
                _length = long.MaxValue;
                _position = _forward.Position;
            }
        }

        /// <summary>The offset of the next header block to read. After the end-of-archive marker, the marker's offset.</summary>
        internal long Position => _position;
        /// <summary>Headers read so far, including those passed in at construction.</summary>
        internal int Count => _count;
        /// <summary>Extended-header bytes read so far, including those passed in at construction.</summary>
        internal long MetadataBytes => _metadata;

        /// <summary>Returns the next member, or null after the end-of-archive marker or the end of the input.</summary>
        internal TarArchiveEntry? Next(CancellationToken token) {
            if (_done) return null;
            try {
                TarArchiveEntry? entry = ReadNext(token);
                if (entry == null) _done = true;
                return entry;
            } catch (OfficeInvalidFileException error) when (error.Offset == null) {
                _done = true;
                // Every check concerns the header block that starts at the current position, or the records it introduces.
                throw ArchiveCorruption.At(_position, error.Message, error.InnerException);
            }
        }

        private bool AtEnd(long position) {
            if (_forward == null) return position == _length;
            if (_forward.TrySkipTo(position)) return !_forward.HasMoreData();
            if (_forward.Position < _bodyEnd) throw ArchiveCorruption.Create("A TAR member body is truncated.");
            // A producer may omit the last member's padding.
            return true;
        }

        private TarArchiveEntry? ReadNext(CancellationToken token) {
            long length = _length;
            while (true) {
                token.ThrowIfCancellationRequested();
                long position = _position;
                bool pending = _local != null || _longName != null || _longLink != null;
                if (AtEnd(position)) {
                    if (pending) throw ArchiveCorruption.Create("The TAR archive ends after an extended header.");
                    return null;
                }
                if (length - position < Block) throw ArchiveCorruption.Create("The TAR archive ends inside a header block.");
                ReadExactly(_source, position, _block, token);
                byte[] block = _block;
                if (IsZeroBlock(block)) {
                    if (pending) throw ArchiveCorruption.Create("An extended TAR header is followed by the end-of-archive marker.");
                    // One zero block followed by EOF or a second zero block ends the archive; anything else is corrupt.
                    if (AtEnd(position + Block)) return null;
                    if (length - position < 2 * Block) throw ArchiveCorruption.Create("The TAR end-of-archive marker is truncated.");
                    var next = new byte[Block];
                    ReadExactly(_source, position + Block, next, token);
                    if (!IsZeroBlock(next)) throw ArchiveCorruption.Create("A TAR header block is empty.");
                    return null;
                }
                if (!TryParseOctal(block, 148, 8, out long checksum) || !ChecksumMatches(block, checksum))
                    throw ArchiveCorruption.Create("A TAR header checksum does not match.");
                char type = (char)block[156];
                bool posix = block[257] == 'u' && block[258] == 's' && block[259] == 't' && block[260] == 'a' && block[261] == 'r' && block[262] == 0;
                long size = ParseNumber(block, 124, 12, "size");
                if (size < 0) throw ArchiveCorruption.Create("A TAR member declares a negative size.");
                long dataOffset = position + Block;
                if (size > long.MaxValue - Block) throw ArchiveCorruption.Create("A TAR member size is too large.");
                switch (type) {
                    case 'x':
                    case 'g': {
                        var records = ReadExtension(_source, dataOffset, size, length, _limits, ref _metadata, token);
                        ParsePax(records, type == 'g' ? _global : _local ??= new Dictionary<string, string>(StringComparer.Ordinal),
                            type == 'x', _limits.TarLegacyCodePage, ref _sparseRecords, ref _extensions, token);
                        Advance(dataOffset, size, length);
                        continue;
                    }
                    case 'L':
                    case 'K': {
                        byte[] value = ReadExtension(_source, dataOffset, size, length, _limits, ref _metadata, token);
                        int end = Array.IndexOf(value, (byte)0); if (end < 0) end = value.Length;
                        string text = DecodeName(value, 0, end, "GNU long " + (type == 'L' ? "name" : "link"), _limits.TarLegacyCodePage);
                        if (type == 'L') _longName = text; else _longLink = text;
                        Advance(dataOffset, size, length);
                        continue;
                    }
                    case 'V':
                        Advance(dataOffset, size, length);
                        continue;
                    case 'M': case 'N':
                        throw new NotSupportedException("Multi-volume and old long-name TAR members are not supported.");
                }
                Dictionary<string, string>? effective = _local == null && _global.Count == 0 ? null : Merge(_global, _local);
                // A deleted size has no replacement boundary, so the header size stays in force.
                if (effective != null && effective.TryGetValue("size", out string? paxSize) && paxSize.Length != 0) size = ParseDecimal(paxSize, "size");
                string? paxPath = null;
                if (effective != null && effective.TryGetValue("path", out string? deletedOrPath)) {
                    if (deletedOrPath.Length == 0) throw ArchiveCorruption.Create("A pax header deletes the TAR member name.");
                    paxPath = deletedOrPath;
                }
                TarSparseMap? sparse = null;
                if (type == 'S') {
                    if (_forward != null) throw new NotSupportedException("Sparse TAR members cannot be read from a forward-only stream.");
                    sparse = TarSparseMap.ReadOldGnu(block, _source, ref dataOffset, size, length, _limits, ref _metadata, token);
                }
                if (size > length - dataOffset) throw ArchiveCorruption.Create("A TAR member body is truncated.");
                if (effective != null && effective.Any(IsActiveSparseAttribute)) {
                    if (_forward != null) throw new NotSupportedException("Sparse TAR members cannot be read from a forward-only stream.");
                    if (_sparseRecords == null || _global.Any(pair => IsActiveSparseAttribute(pair) && _local?.ContainsKey(pair.Key) != true))
                        throw new NotSupportedException("Global GNU sparse PAX records are not supported.");
                    if (type is not ('0' or '\0')) throw ArchiveCorruption.Create("Only regular TAR members can have a GNU sparse PAX map.");
                    var sparsePax = new TarSparsePax(_sparseRecords, token);
                    sparse = TarSparseMap.Read(sparsePax, _source, dataOffset, size, _limits, ref _metadata, token);
                }
                long logicalSize = sparse?.Length ?? size;
                string name = sparse?.Name ?? paxPath ?? _longName ?? HeaderName(block, posix, _limits.TarLegacyCodePage);
                string? link = type is not ('1' or '2') ? null
                    : effective != null && effective.TryGetValue("linkpath", out string? paxLink) ? paxLink
                    : _longLink ?? DecodeName(block, 157, FieldLength(block, 157, 100), "link name", _limits.TarLegacyCodePage);
                ArchiveEntryKind kind;
                switch (type) {
                    case '0': case '\0': case '7': case 'S':
                        kind = sparse == null && name.EndsWith("/", StringComparison.Ordinal) && size == 0 ? ArchiveEntryKind.Directory : ArchiveEntryKind.File; break;
                    case '5': case 'D': kind = ArchiveEntryKind.Directory; break;
                    case '1': kind = ArchiveEntryKind.HardLink; break;
                    case '2': kind = ArchiveEntryKind.SymbolicLink; break;
                    case '3': case '4': case '6': kind = ArchiveEntryKind.Special; break;
                    default: throw new NotSupportedException("Unsupported TAR member type '" + type + "'.");
                }
                DateTimeOffset? time = effective != null && effective.TryGetValue("mtime", out string? paxTime)
                    ? paxTime.Length == 0 ? null : ParseTime(paxTime)
                    : ToTime(ParseNumber(block, 136, 12, "mtime"));
                int mode = (int)(ParseNumber(block, 100, 8, "mode") & 0xfff);
                if (_count >= _limits.Entries) throw ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxEntryCount), _limits.Entries);
                _limits.Operation.AdmitEntries(1);
                if (_checkEntrySize && kind == ArchiveEntryKind.File) _limits.CheckEntry(logicalSize);
                var entry = new TarArchiveEntry(_count++, name.TrimEnd('/'), kind, kind == ArchiveEntryKind.File ? logicalSize : 0,
                    link, time, mode, dataOffset, kind == ArchiveEntryKind.File ? size : 0, sparse, _extensions?.ToArray()) {
                    Owner = ReadOwner(block, effective)
                };
                _local = null; _sparseRecords = null; _extensions = null; _longName = null; _longLink = null;
                Advance(dataOffset, size, length);
                return entry;
            }
        }

        /// <summary>Owner and group are descriptive, so a field that cannot be read is left out instead of failing the member.
        /// Neighbouring members usually share one owner, and then one object.</summary>
        private ArchiveOwner? ReadOwner(byte[] block, Dictionary<string, string>? pax) {
            // The same fields under the same kind of header mean the same owner.
            if (pax != null) return ParseOwner(block, pax);
            var ids = new ReadOnlySpan<byte>(block, 108, 16);
            var names = new ReadOnlySpan<byte>(block, 257, 72);
            if (!ids.SequenceEqual(new ReadOnlySpan<byte>(_ownerFields, 0, 16)) || !names.SequenceEqual(new ReadOnlySpan<byte>(_ownerFields, 16, 72))) {
                ids.CopyTo(_ownerFields);
                names.CopyTo(new Span<byte>(_ownerFields, 16, 72));
                _fieldOwner = ParseOwner(block, null);
            }
            return _fieldOwner;
        }

        private ArchiveOwner? ParseOwner(byte[] block, Dictionary<string, string>? pax) {
            // Only ustar and GNU headers have name fields; older ones may hold anything there.
            bool named = block[257] == 'u' && block[258] == 's' && block[259] == 't' && block[260] == 'a' && block[261] == 'r';
            string? user = Name("uname", 265), group = Name("gname", 297);
            ulong? userId = Id("uid", 108), groupId = Id("gid", 116);
            if (user == null && group == null && userId == null && groupId == null) return null;
            if (_owner == null || _owner.UserName != user || _owner.GroupName != group || _owner.UserId != userId || _owner.GroupId != groupId)
                _owner = new ArchiveOwner(user, group, userId, groupId);
            return _owner;

            string? Name(string key, int offset) {
                if (pax != null && pax.TryGetValue(key, out string? value)) return value.Length == 0 ? null : value;
                int length = named ? FieldLength(block, offset, 32) : 0;
                return length == 0 ? null : DecodeOwner(block, offset, length);
            }

            ulong? Id(string key, int offset) {
                if (pax != null && pax.TryGetValue(key, out string? value))
                    return ulong.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out ulong id) ? id : null;
                if ((block[offset] & 0x80) != 0) {
                    try { return ParseNumber(block, offset, 8, key) is >= 0 and var number ? (ulong)number : null; }
                    catch (OfficeInvalidFileException) { return null; }
                }
                for (int index = offset; index < offset + 8; index++)
                    if (block[index] is not (0 or (byte)' ')) return TryParseOctal(block, offset, 8, out long octal) ? (ulong)octal : null;
                return null;
            }
        }

        private void Advance(long dataOffset, long size, long length) {
            long padded = (size + Block - 1) / Block * Block;
            _bodyEnd = dataOffset + size;
            // A producer may omit the last member's padding; the content itself was already bounds-checked.
            _position = padded > length - dataOffset ? length : dataOffset + padded;
        }
    }

    /// <summary>Removes leading "./" segments so archives made with "tar -C dir ." map to relative paths. Returns null for the root.</summary>
    internal static string? RelativeName(string name) {
        string value = name;
        while (value.StartsWith("./", StringComparison.Ordinal)) value = value.Substring(2).TrimStart('/');
        return value.Length == 0 || value == "." ? null : value;
    }

    /// <summary>Combines global and local pax records. An empty value is kept as a deletion marker: it hides the header
    /// field and any earlier global value until a later nonempty value replaces it.</summary>
    private static Dictionary<string, string> Merge(Dictionary<string, string> global, Dictionary<string, string>? local) {
        var merged = new Dictionary<string, string>(global, StringComparer.Ordinal);
        if (local != null) foreach (var pair in local) merged[pair.Key] = pair.Value;
        return merged;
    }

    private static byte[] ReadExtension(Stream source, long offset, long size, long length, ArchiveLimits limits, ref long metadata,
        CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (offset > length || size > length - offset) throw ArchiveCorruption.Create("A TAR extended header is truncated.");
        ArchiveLimits.Add(ref metadata, size, Math.Min(limits.Metadata, int.MaxValue), nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        var value = new byte[size];
        ReadExactly(source, offset, value);
        return value;
    }

    private static bool IsActiveSparseAttribute(KeyValuePair<string, string> pair) =>
        pair.Value.Length != 0 && pair.Key.StartsWith(TarSparsePax.Prefix, StringComparison.Ordinal);

    /// <summary>Reads pax records. Only the keys this reader interprets are decoded as text; every other value can hold any
    /// bytes (extended attributes do), so a member's own ones are kept as stored.</summary>
    private static void ParsePax(byte[] data, Dictionary<string, string> target, bool perMember, int? codePage,
        ref List<KeyValuePair<string, string>>? sparseRecords, ref MemoryStream? extensions, CancellationToken token) {
        int offset = 0;
        var records = new Dictionary<string, string>(StringComparer.Ordinal);
        while (offset < data.Length) {
            token.ThrowIfCancellationRequested();
            if (data[offset] == 0) {
                for (int index = offset; index < data.Length; index++)
                    if (data[index] != 0) throw ArchiveCorruption.Create("A pax header has data after its records.");
                break;
            }
            int space = Array.IndexOf(data, (byte)' ', offset);
            if (space <= offset || space - offset > 19) throw ArchiveCorruption.Create("A pax record length is malformed.");
            long recordLength = 0;
            for (int index = offset; index < space; index++) {
                if (data[index] < '0' || data[index] > '9') throw ArchiveCorruption.Create("A pax record length is malformed.");
                recordLength = recordLength * 10 + (data[index] - '0');
            }
            if (recordLength < space - offset + 3 || recordLength > data.Length - offset || data[offset + recordLength - 1] != '\n')
                throw ArchiveCorruption.Create("A pax record is malformed.");
            int end = offset + (int)recordLength - 1;
            int equals = Array.IndexOf(data, (byte)'=', space + 1, end - space - 1);
            if (equals <= space + 1) throw ArchiveCorruption.Create("A pax record has no key.");
            string key = StoredKey(data, space + 1, equals - space - 1);
            int start = equals + 1, count = end - start, record = offset;
            offset = end + 1;
            string value;
            switch (key) {
                case "path":
                case "linkpath":
                case TarSparsePax.Prefix + "name":
                    value = DecodeName(data, start, count, "pax " + key, codePage);
                    break;
                case "size":
                case "mtime":
                case "hdrcharset":
                    value = Decode(data, start, count, "pax " + key);
                    break;
                // The writer sets owners itself, so an edited archive has the same ones on every member.
                case "uid":
                case "gid":
                case "uname":
                case "gname":
                    // Text that is not UTF-8 counts as absent, and so hides the shortened header field.
                    value = DecodeOwner(data, start, count) ?? string.Empty;
                    break;
                default:
                    if (key.StartsWith(TarSparsePax.Prefix, StringComparison.Ordinal)) goto case "size";
                    // Kept as stored bytes: a header can hold millions of tiny records, so they never become objects of their own.
                    if (perMember)
                        (extensions ??= new MemoryStream()).Write(data, record, offset - record);
                    continue;
            }
            if (perMember && key.StartsWith(TarSparsePax.Prefix, StringComparison.Ordinal)) {
                sparseRecords ??= new List<KeyValuePair<string, string>>();
                ArchiveLimits.Check(sparseRecords.Count + 1L, TarSparsePax.MaxAttributes, "TAR sparse attributes");
                sparseRecords.Add(new KeyValuePair<string, string>(key, value));
            }
            records[key] = value;
        }
        // BINARY says that the producer stored names it could not convert. They still decode as UTF-8 or the chosen code page.
        if (records.TryGetValue("hdrcharset", out string? charset) && charset is not ("ISO-IR 10646 2000 UTF-8" or "BINARY" or ""))
            throw new NotSupportedException("Unsupported pax header character set: " + charset);
        foreach (var pair in records) target[pair.Key] = pair.Value;
    }

    private static string HeaderName(byte[] block, bool posix, int? codePage) {
        int length = FieldLength(block, 0, 100);
        if (!posix || block[345] == 0) return DecodeName(block, 0, length, "name", codePage);
        int prefix = FieldLength(block, 345, 155);
        var path = new byte[prefix + 1 + length];
        Buffer.BlockCopy(block, 345, path, 0, prefix);
        path[prefix] = (byte)'/';
        Buffer.BlockCopy(block, 0, path, prefix + 1, length);
        return DecodeName(path, 0, path.Length, "name", codePage);
    }

    private static int FieldLength(byte[] block, int offset, int length) {
        int end = Array.IndexOf(block, (byte)0, offset, length);
        return end < 0 ? length : end - offset;
    }

    private static string StoredKey(byte[] bytes, int offset, int count) {
        var characters = new char[count];
        for (int index = 0; index < count; index++) characters[index] = (char)bytes[offset + index];
        return new string(characters);
    }

    /// <summary>Decodes a member name or link target: UTF-8 when the bytes are valid UTF-8, otherwise the caller's code page.
    /// TAR does not record the encoding, so without a code page such a name is refused.</summary>
    private static string DecodeName(byte[] bytes, int offset, int count, string field, int? codePage) {
        try { return StrictUtf8.GetString(bytes, offset, count); }
        catch (DecoderFallbackException error) {
            if (codePage is not { } page || page == 65001)
                throw ArchiveCorruption.Create("The TAR " + field + " is not valid UTF-8. Set TarLegacyCodePage to the code page it was written in.", error);
        }
        try {
            return OfficeCodePages.GetEncoding(codePage.Value, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(bytes, offset, count);
        } catch (DecoderFallbackException error) {
            throw ArchiveCorruption.Create("The TAR " + field + " is not valid in the selected code page.", error);
        } catch (ArgumentException error) {
            throw new NotSupportedException("Unsupported TAR name encoding.", error);
        }
    }

    private static string? DecodeOwner(byte[] bytes, int offset, int count) {
        try { return StrictUtf8.GetString(bytes, offset, count); }
        catch (DecoderFallbackException) { return null; }
    }

    private static string Decode(byte[] bytes, int offset, int count, string field) {
        try { return StrictUtf8.GetString(bytes, offset, count); }
        catch (DecoderFallbackException error) { throw ArchiveCorruption.Create("The TAR " + field + " is not valid UTF-8.", error); }
    }

    private static bool ChecksumMatches(byte[] block, long stored) {
        // The checksum field itself counts as spaces. Old producers summed signed bytes.
        long sum = SumBytes(block) + 8 * ' ', high = 0;
        for (int index = 148; index < 156; index++) sum -= block[index];
        if (stored == sum) return true;
        for (int index = 0; index < Block; index++) if (block[index] >= 0x80 && (index < 148 || index >= 156)) high++;
        return stored == sum - 256 * high;
    }

    private static long SumBytes(byte[] block) {
#if NET8_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            // 64 additions of at most 255 to each of the eight counters stay below 65,536.
            Vector128<ushort> sums = Vector128<ushort>.Zero;
            for (int offset = 0; offset < Block; offset += Vector128<byte>.Count) {
                Vector128<byte> bytes = Vector128.Create(block, offset);
                sums += Vector128.WidenLower(bytes) + Vector128.WidenUpper(bytes);
            }
            return Vector128.Sum(Vector128.WidenLower(sums) + Vector128.WidenUpper(sums));
        }
#endif
        long sum = 0;
        for (int index = 0; index < Block; index++) sum += block[index];
        return sum;
    }

    internal static long ParseNumber(byte[] block, int offset, int length, string field) {
        if ((block[offset] & 0x80) != 0) {
            // GNU base-256: big-endian two's complement with the marker bit in the first byte.
            bool negative = (block[offset] & 0x40) != 0;
            long value = negative ? -1 : 0;
            for (int index = 0; index < length; index++) {
                byte part = index == 0 ? (byte)(negative ? block[offset] | 0x80 : block[offset] & 0x7f) : block[offset + index];
                if (index < length - 8 && part != (negative ? 0xff : 0))
                    throw ArchiveCorruption.Create("The TAR " + field + " field overflows.");
                value = value << 8 | part;
            }
            if (!negative && value < 0) throw ArchiveCorruption.Create("The TAR " + field + " field overflows.");
            return value;
        }
        if (!TryParseOctal(block, offset, length, out long result)) throw ArchiveCorruption.Create("The TAR " + field + " field is not octal.");
        return result;
    }

    private static bool TryParseOctal(byte[] block, int offset, int length, out long value) {
        value = 0;
        int index = offset, end = offset + length;
        while (index < end && (block[index] == ' ' || block[index] == 0)) index++;
        for (; index < end && block[index] >= '0' && block[index] <= '7'; index++) {
            if (value > long.MaxValue >> 3) return false;
            value = value << 3 | (long)(block[index] - '0');
        }
        for (; index < end; index++) if (block[index] != ' ' && block[index] != 0) return false;
        return true;
    }

    internal static long ParseDecimal(string text, string field) {
        if (text.Length == 0 || text.Length > 19 || text.Any(character => character < '0' || character > '9')
            || !long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out long value))
            throw ArchiveCorruption.Create("The pax " + field + " value is not a nonnegative decimal number.");
        return value;
    }

    private static DateTimeOffset? ParseTime(string text) {
        int dot = text.IndexOf('.');
        string whole = dot < 0 ? text : text.Substring(0, dot);
        bool negative = whole.StartsWith("-", StringComparison.Ordinal);
        string digits = negative ? whole.Substring(1) : whole;
        string fraction = dot < 0 ? string.Empty : text.Substring(dot + 1);
        if (digits.Length == 0 || digits.Length > 18 || digits.Any(character => character < '0' || character > '9')
            || fraction.Any(character => character < '0' || character > '9'))
            throw ArchiveCorruption.Create("The pax mtime value is malformed.");
        long seconds = long.Parse(digits, NumberStyles.None, CultureInfo.InvariantCulture);
        DateTimeOffset? time = ToTime(negative ? -seconds : seconds);
        if (time == null || fraction.Length == 0) return time;
        long ticks = long.Parse((fraction + "0000000").Substring(0, 7), NumberStyles.None, CultureInfo.InvariantCulture);
        try { return negative ? time.Value.AddTicks(-ticks) : time.Value.AddTicks(ticks); }
        catch (ArgumentOutOfRangeException) { return null; }
    }

    private static DateTimeOffset? ToTime(long seconds) =>
        seconds < -62135596800L || seconds > 253402300799L ? null : DateTimeOffset.FromUnixTimeSeconds(seconds);

    internal static void ReadExactly(Stream source, long offset, byte[] buffer, CancellationToken token = default) {
        source.Position = offset;
        ReadExactly(source, buffer, token);
    }

    internal static void ReadExactly(Stream source, byte[] buffer, CancellationToken token) {
        int total = 0;
        while (total < buffer.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, total, Math.Min(65536, buffer.Length - total));
            if (read <= 0) break;
            total += read;
        }
        token.ThrowIfCancellationRequested();
        if (total != buffer.Length) throw ArchiveCorruption.Create("The TAR archive is truncated.");
    }
}
