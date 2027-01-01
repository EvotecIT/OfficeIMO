using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// Read-only ZIP container for Open XML packages. The central directory is scanned once by
/// <see cref="OfficeArchiveSafety"/>, which rejects layouts other readers could resolve differently; members are
/// inflated on demand into exactly sized buffers and checked against
/// their declared length and CRC-32.
/// </summary>
internal sealed class OfficeZipPackageReader : IDisposable {
    private const int MaxEntries = 100_000;
    // Larger members of a file are decoded from it piece by piece instead of being held packed as well. Decoding from one
    // buffer is faster on .NET 8 and later only.
#if NET8_0_OR_GREATER
    private const int MaxBufferedPayload = 16 * 1024 * 1024;
#else
    private const int MaxBufferedPayload = 1024 * 1024;
#endif

    private readonly Stream _source;
    private readonly bool _leaveOpen;
    private readonly byte[]? _buffer;
    private readonly int _bufferOrigin;
    private readonly int _bufferLength;
    private readonly OfficeArchiveSafety.ZipCentralDirectoryRecord[] _records;
    private readonly Dictionary<string, int> _entries;
    private readonly long _maximumEntryLength;

    private OfficeZipPackageReader(Stream source, bool leaveOpen, ArraySegment<byte> buffer,
        OfficeArchiveSafety.ZipCentralDirectoryRecord[] records, Dictionary<string, int> entries, long maximumEntryLength) {
        _source = source;
        _leaveOpen = leaveOpen;
        _buffer = buffer.Array;
        _bufferOrigin = buffer.Offset;
        _bufferLength = buffer.Count;
        _records = records;
        _entries = entries;
        _maximumEntryLength = maximumEntryLength;
    }

    /// <summary>Number of members, including the content-types catalog and relationship parts.</summary>
    internal int Count => _records.Length;

    /// <summary>Opens the ZIP archive that starts at the current position of a readable, seekable stream.</summary>
    /// <exception cref="InvalidDataException">The archive is malformed, ambiguous or repeats a member name.</exception>
    internal static OfficeZipPackageReader Open(Stream source, bool leaveOpen = false, long maximumEntryLength = 1L << 30,
        int? maximumEntries = null) =>
        OpenCore(source, leaveOpen, maximumEntries ?? MaxEntries, createEntryLimitException: null, maximumEntryLength);

    /// <summary>Opens a package with a caller's lower central-directory entry limit.</summary>
    internal static OfficeZipPackageReader Open(Stream source, bool leaveOpen, int maximumEntries,
        Func<int, Exception>? createEntryLimitException, long maximumEntryLength = 1L << 30) =>
        OpenCore(source, leaveOpen, Math.Min(maximumEntries, MaxEntries), createEntryLimitException, maximumEntryLength);

    private static OfficeZipPackageReader OpenCore(Stream source, bool leaveOpen, int entryLimit,
        Func<int, Exception>? createEntryLimitException, long maximumEntryLength) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead || !source.CanSeek) throw new ArgumentException("The package stream must be readable and seekable.", nameof(source));
        long origin = source.Position;
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        OfficeArchiveSafety.ZipCentralDirectoryScanResult scan = OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(
            source, source.Length - origin, entryLimit, records);
        if (!scan.IsValid) throw new InvalidDataException(scan.Error ?? "The package is not a valid ZIP archive.");
        if (scan.LimitExceeded) throw createEntryLimitException?.Invoke(entryLimit) ??
            new InvalidDataException("The package has more members than an Open XML reader accepts.");

        var entries = new Dictionary<string, int>(records.Count, OfficeAsciiIgnoreCaseComparer.Instance);
        for (int index = 0; index < records.Count; index++) {
            string name = DecodeName(records[index].NameBytes);
            // OPC part names compare without regard to ASCII case, so two such members name the same part.
            if (entries.ContainsKey(name)) throw new InvalidDataException("The package has a duplicate member '" + name + "'.");
            entries.Add(name, index);
        }

        ArraySegment<byte> buffer = default;
        if (source is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> segment)) buffer = segment;
        return new OfficeZipPackageReader(source, leaveOpen, buffer, records.ToArray(), entries, maximumEntryLength);
    }

    /// <summary>
    /// A reader over <paramref name="source"/>, a readable stream holding the same archive bytes from its start, that
    /// reuses this reader's directory instead of scanning the archive again.
    /// </summary>
    internal OfficeZipPackageReader Reopen(MemoryStream source, bool leaveOpen) {
        ArraySegment<byte> buffer = source.TryGetBuffer(out ArraySegment<byte> segment) ? segment : default;
        return new OfficeZipPackageReader(source, leaveOpen, buffer, _records, _entries, _maximumEntryLength);
    }

    /// <summary>
    /// A reader over <paramref name="source"/> that reuses this reader's directory, or null when the stream does not hold
    /// the very buffer this reader was opened on.
    /// </summary>
    internal OfficeZipPackageReader? TryReopen(MemoryStream source) =>
        _buffer != null && source.TryGetBuffer(out ArraySegment<byte> segment) && ReferenceEquals(segment.Array, _buffer)
            && segment.Offset == _bufferOrigin && segment.Count == _bufferLength
            ? Reopen(source, leaveOpen: false) : null;

    /// <summary>Member names in central-directory order.</summary>
    internal IEnumerable<string> Names => _entries.Keys;

    /// <summary>Returns whether the archive has a member with this name (ASCII case-insensitive).</summary>
    internal bool Contains(string name) => _entries.ContainsKey(name);

    /// <summary>The uncompressed length a member declares in the central directory.</summary>
    internal bool TryGetLength(string name, out long length) {
        bool found = _entries.TryGetValue(name, out int index);
        length = found ? _records[index].UncompressedSize : 0;
        return found;
    }

    /// <summary>Inflates one member into a buffer the caller disposes.</summary>
    /// <returns><see langword="false"/> when no member has this name.</returns>
    /// <exception cref="InvalidDataException">The member's local header, length or checksum disagrees with the directory.</exception>
    internal bool TryRead(string name, out OfficePooledBytes content) {
        if (!_entries.TryGetValue(name, out int index)) {
            content = default;
            return false;
        }
        content = Read(_records[index]);
        return true;
    }

    /// <summary>Opens a member without allocating a buffer for its decoded contents.</summary>
    internal OfficeZipMemberReadStream? OpenMember(string name, bool validateWhileReading = false) {
        if (!_entries.TryGetValue(name, out int index)) return null;
        OfficeArchiveSafety.ZipCentralDirectoryRecord record = _records[index];
        EnsureReadable(record);
        long payload = OfficeArchiveSafety.ValidateEntryPayload(_source, record);
        Stream compressed = _buffer == null
            ? new SeekableReadWindowStream(_source, payload, record.CompressedSize, preserveSourcePosition: true)
            : new MemoryStream(_buffer, checked(_bufferOrigin + (int)payload), checked((int)record.CompressedSize), writable: false, publiclyVisible: true);
        return new OfficeZipMemberReadStream(compressed, record, validateWhileReading);
    }

    /// <summary>Copies and verifies a member without materializing its expanded contents.</summary>
    internal bool TryCopyTo(string name, Stream destination) {
        if (!_entries.TryGetValue(name, out int index)) return false;
        OfficeArchiveSafety.ZipCentralDirectoryRecord record = _records[index];
        EnsureReadable(record);
        using Stream source = OfficeArchiveSafety.OpenEntryPayload(_source, record);
        long remaining = record.UncompressedSize;
        using OfficePooledBytes buffer = OfficePooledBytes.Rent((int)Math.Min(81920, remaining));
        uint checksum = OfficeCrc32.Begin();
        while (remaining > 0) {
            int count = source.Read(buffer.Array, 0, (int)Math.Min(buffer.Length, remaining));
            if (count == 0) throw new InvalidDataException("A package member ends before its declared length.");
            checksum = OfficeCrc32.Append(checksum, buffer.Array, 0, count);
            destination.Write(buffer.Array, 0, count);
            remaining -= count;
        }
        if (source.ReadByte() != -1) throw new InvalidDataException("A package member inflates past its declared length.");
        if (OfficeCrc32.Complete(checksum) != record.Crc32)
            throw new InvalidDataException("A package member does not match its ZIP checksum.");
        return true;
    }

    /// <summary>Opens a member for incremental reads, so callers can enforce their own decoded-byte budget.</summary>
    internal Stream OpenMemberStream(string name, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!_entries.TryGetValue(name, out int index))
            throw new InvalidDataException("The package has no member '" + name + "'.");
        OfficeArchiveSafety.ZipCentralDirectoryRecord record = _records[index];
        long payload = OfficeArchiveSafety.ValidateEntryPayload(_source, record);
        Stream compressed = _buffer != null
            ? new MemoryStream(_buffer, checked(_bufferOrigin + (int)payload), checked((int)record.CompressedSize), writable: false)
            : new SeekableReadWindowStream(_source, payload, record.CompressedSize, preserveSourcePosition: true, cancellationToken);
        return record.CompressionMethod == 0 ? compressed : new DecodedMemberStream(compressed, record.UncompressedSize);
    }

    // The packaging reader exposes at most the declared decoded size. Stop at that boundary without
    // decompressing the rest of a member when a consumer reaches its own budget first.
    private sealed class DecodedMemberStream(Stream compressed, long length) : Stream {
        private readonly DeflateStream _decoder = new(compressed, CompressionMode.Decompress);
        private long _remaining = length;

        public override bool CanRead => _decoder.CanRead;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || offset > buffer.Length - count)
                throw new ArgumentOutOfRangeException(nameof(count));
            if (_remaining == 0) {
#if NETFRAMEWORK
                // The framework packaging reader rejects an inconsistent decoded size.
                if (count != 0 && _decoder.ReadByte() >= 0)
                    throw new InvalidDataException("Compressed part has inconsistent data length.");
#endif
                return 0;
            }
            int read = _decoder.Read(buffer, offset, (int)Math.Min(count, _remaining));
#if NETFRAMEWORK
            if (count != 0 && read == 0)
                throw new InvalidDataException("Compressed part has inconsistent data length.");
#endif
            _remaining -= read;
            return read;
        }

        protected override void Dispose(bool disposing) {
            if (disposing) _decoder.Dispose();
            base.Dispose(disposing);
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    /// <summary>The name of the member at a central-directory position.</summary>
    internal string GetName(int index) => DecodeName(_records[index].NameBytes);

    /// <summary>
    /// Reads a member's compressed bytes as stored, for copying it to another archive without inflating it. The local
    /// header is checked against the central directory; the content is not inflated or checked against its CRC-32. For a
    /// package held in memory the bytes are the package's own, so the member is used before the package closes.
    /// </summary>
    /// <returns><see langword="false"/> when no member has this name, or it is encrypted or uses another method.</returns>
    internal bool TryReadStored(string name, out OfficeZipStoredMember member) {
        member = default;
        if (!_entries.TryGetValue(name, out int index)) return false;
        OfficeArchiveSafety.ZipCentralDirectoryRecord record = _records[index];
        if (!OfficeArchiveSafety.HasSupportedZipFlags(record.SupportFlags, record.CompressionMethod) || record.CompressedSize > int.MaxValue - 64) return false;
        long payload = OfficeArchiveSafety.ValidateEntryPayload(_source, record);
        int count = (int)record.CompressedSize;
        OfficePooledBytes rented = default;
        ArraySegment<byte> bytes;
        if (_buffer != null) {
            bytes = new ArraySegment<byte>(_buffer, checked(_bufferOrigin + (int)payload), count);
        } else {
            rented = OfficePooledBytes.Rent(count);
            try {
                _source.Position = payload;
                ReadExactly(_source, rented.Array, count);
            } catch {
                rented.Dispose();
                throw;
            }
            bytes = new ArraySegment<byte>(rented.Array, 0, count);
        }
        member = new OfficeZipStoredMember(bytes, rented, record.CompressionMethod, record.Flags, record.DosTime, record.DosDate, record.Crc32, record.UncompressedSize);
        return true;
    }

    private OfficePooledBytes Read(OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
        EnsureReadable(record);
        long payload = OfficeArchiveSafety.ValidateEntryPayload(_source, record);
        int length = (int)record.UncompressedSize;
        OfficePooledBytes content = OfficePooledBytes.Rent(length);
        try {
            if (record.CompressionMethod == 0) {
                CopyStored(payload, content.Array, length);
            } else {
                Inflate(payload, record.CompressedSize, content.Array, length);
            }
            if (OfficeCrc32.Compute(content.Array, 0, length) != record.Crc32) {
                throw new InvalidDataException("A package member does not match its ZIP checksum.");
            }
            return content;
        } catch {
            content.Dispose();
            throw;
        }
    }

    private void EnsureReadable(OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
        if (!OfficeArchiveSafety.HasSupportedZipFlags(record.SupportFlags, record.CompressionMethod))
            throw new InvalidDataException("A package member is encrypted or uses an unsupported compression method.");
        if (record.UncompressedSize > _maximumEntryLength || record.UncompressedSize > int.MaxValue - 64)
            throw new InvalidDataException("A package member is larger than the reader accepts.");
        if (record.CompressionMethod != 0 && record.UncompressedSize / OfficeArchiveSafety.MaximumDeflateRatio > record.CompressedSize)
            throw new InvalidDataException("A package member states a length that its compressed data cannot reach.");
    }

    private void CopyStored(long payload, byte[] target, int length) {
        if (_buffer != null) {
            Buffer.BlockCopy(_buffer, checked(_bufferOrigin + (int)payload), target, 0, length);
            return;
        }
        _source.Position = payload;
        ReadExactly(_source, target, length);
    }

    private void Inflate(long payload, long compressedLength, byte[] target, int length) {
        if (compressedLength > int.MaxValue) throw new InvalidDataException("A package member is larger than the reader accepts.");
        int count = (int)compressedLength;
        // One managed pass decodes the member and proves its Deflate framing ends exactly at the compressed length,
        // which DeflateStream does not report: it stops at the final block and also stops quietly at the end of
        // truncated input.
        if (_buffer != null) {
            if (!OfficeDeflateStreamValidator.TryInflateExact(_buffer, checked(_bufferOrigin + (int)payload), count, target, length, null)) {
                throw new InvalidDataException("A package member has invalid or incomplete Deflate framing.");
            }
            return;
        }
        if (count > MaxBufferedPayload) {
            using Stream inflater = OfficeDeflateStreamValidator.OpenInflateStream(
                new SeekableReadWindowStream(_source, payload, compressedLength), length, CancellationToken.None);
            ReadExactly(inflater, target, length);
            // Reading on to the end checks the final block and the packed length.
            if (inflater.ReadByte() != -1) throw new InvalidDataException("A package member inflates past its declared length.");
            return;
        }
        byte[] compressed = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Max(1, count));
        try {
            _source.Position = payload;
            ReadExactly(_source, compressed, count);
            if (!OfficeDeflateStreamValidator.TryInflateExact(compressed, 0, count, target, length, null)) {
                throw new InvalidDataException("A package member has invalid or incomplete Deflate framing.");
            }
        } finally {
            System.Buffers.ArrayPool<byte>.Shared.Return(compressed);
        }
    }

    private static void ReadExactly(Stream stream, byte[] target, int length) {
        int offset = 0;
        while (offset < length) {
            int read = stream.Read(target, offset, length - offset);
            if (read <= 0) throw new InvalidDataException("A package member ends before its declared length.");
            offset += read;
        }
    }

    // Some Windows tools store member names with backslashes, which Office reads as slashes.
    private static string DecodeName(byte[] bytes) => DecodeCharacters(bytes).Replace('\\', '/');

    private static string DecodeCharacters(byte[] bytes) {
        for (int index = 0; index < bytes.Length; index++) {
            if (bytes[index] >= 0x80) {
                // OPC writers percent-encode non-ASCII part names; names that still carry raw bytes are read as UTF-8
                // whether or not the language-encoding flag is set.
                return Encoding.UTF8.GetString(bytes);
            }
        }
#if NET8_0_OR_GREATER
        return Encoding.ASCII.GetString(bytes);
#else
        return Encoding.ASCII.GetString(bytes, 0, bytes.Length);
#endif
    }

    public void Dispose() {
        if (!_leaveOpen) _source.Dispose();
    }
}

/// <summary>A member's compressed bytes and the ZIP fields needed to write it to another archive unchanged.</summary>
internal readonly struct OfficeZipStoredMember : IDisposable {
    private readonly OfficePooledBytes _rented;

    internal OfficeZipStoredMember(ArraySegment<byte> compressed, OfficePooledBytes rented, ushort method, ushort flags, ushort dosTime, ushort dosDate, uint crc, long size) {
        Compressed = compressed;
        _rented = rented;
        Method = method;
        Flags = flags;
        DosTime = dosTime;
        DosDate = dosDate;
        Crc = crc;
        Size = size;
    }

    internal ArraySegment<byte> Compressed { get; }
    internal ushort Method { get; }
    internal ushort Flags { get; }
    internal ushort DosTime { get; }
    internal ushort DosDate { get; }
    internal uint Crc { get; }
    internal long Size { get; }

    public void Dispose() => _rented.Dispose();
}

/// <summary>A byte buffer rented for one package member; <see cref="Length"/> bytes are valid.</summary>
internal readonly struct OfficePooledBytes : IDisposable {
    private OfficePooledBytes(byte[] array, int length) {
        Array = array;
        Length = length;
    }

    internal byte[] Array { get; }
    internal int Length { get; }

    internal static OfficePooledBytes Rent(int length) {
#if NET8_0_OR_GREATER
        return new OfficePooledBytes(length == 0 ? System.Array.Empty<byte>() : System.Buffers.ArrayPool<byte>.Shared.Rent(length), length);
#else
        return new OfficePooledBytes(length == 0 ? System.Array.Empty<byte>() : new byte[length], length);
#endif
    }

    public void Dispose() {
#if NET8_0_OR_GREATER
        if (Array != null && Array.Length > 0) System.Buffers.ArrayPool<byte>.Shared.Return(Array);
#endif
    }
}

/// <summary>Compares strings ignoring the case of ASCII letters only, as OPC part names compare.</summary>
internal sealed class OfficeAsciiIgnoreCaseComparer : IEqualityComparer<string> {
    internal static readonly OfficeAsciiIgnoreCaseComparer Instance = new();

    public bool Equals(string? x, string? y) {
        if (ReferenceEquals(x, y)) return true;
        if (x == null || y == null || x.Length != y.Length) return false;
        for (int index = 0; index < x.Length; index++) {
            if (Fold(x[index]) != Fold(y[index])) return false;
        }
        return true;
    }

    public int GetHashCode(string value) {
        unchecked {
            int hash = (int)2166136261;
            foreach (char character in value) hash = (hash ^ Fold(character)) * 16777619;
            return hash;
        }
    }

    private static char Fold(char value) => value >= 'A' && value <= 'Z' ? (char)(value + 32) : value;
}
