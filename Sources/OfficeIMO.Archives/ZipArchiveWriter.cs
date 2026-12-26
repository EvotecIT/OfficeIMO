using System.Text;
using OfficeIMO.Archives.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>The ZIP method numbers the writer emits.</summary>
internal enum ZipCompressionMethod {
    /// <summary>Uncompressed member bytes (method 0).</summary>
    Stored = 0,
    /// <summary>Deflate-compressed member bytes (method 8).</summary>
    Deflate = 8,
    /// <summary>One bzip2 stream (method 12).</summary>
    BZip2 = 12,
    /// <summary>A dictionary-free Zstandard frame (method 93).</summary>
    Zstandard = 93,
    /// <summary>One XZ stream (method 95) for a nonempty member.</summary>
    Xz = 95
}

/// <summary>How <see cref="ZipArchiveWriterOptions.Password"/> encrypts ZIP files.</summary>
public enum ZipEncryptionMethod {
    /// <summary>WinZip AES-256 (AE-2). The password is encoded as UTF-8.</summary>
    Aes256 = 0,
    /// <summary>Traditional PKWARE encryption (ZipCrypto), for programs that cannot open AES ZIPs. It is weak: someone who
    /// knows about a dozen bytes of one file's data can decrypt the archive without the password, however long the password is.
    /// Use it only for compatibility, never to protect confidential files. The password must be ASCII and not empty,
    /// because programs disagree about the encoding of other characters.</summary>
    WeakZipCrypto = 1
}

/// <summary>Settings for <see cref="ZipArchiveWriter"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ZipArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>The default member compression. Inputs known to be empty when added are stored. If an input's
    /// length is unknown when opened, an empty member may retain the selected compression method.
    /// An empty member using bzip2 or Zstandard writes a complete compressed stream. XZ uses Store for all empty members.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.Deflate;
    /// <summary>When true, members are written straight to the destination and followed by data descriptors
    /// (general purpose bit 3) instead of being staged first. Use it for nonseekable destinations where temporary
    /// storage is unwanted. Members of unknown length are then limited to 4 GiB.</summary>
    public bool DataDescriptors { get; set; }
    /// <summary>When set, encrypts files with <see cref="Encryption"/>, which is WinZip AES-256 (AE-2) by default, and fresh
    /// random bytes per file. Names, sizes and directory records remain clear. It works with every <see cref="Compression"/>.</summary>
    public string? Password { get; set; }
    /// <summary>The encryption <see cref="Password"/> applies. <see cref="ZipEncryptionMethod.WeakZipCrypto"/> is only for
    /// programs that cannot open AES ZIPs, and requires a password.</summary>
    public ZipEncryptionMethod Encryption { get; set; } = ZipEncryptionMethod.Aes256;

    /// <summary>Creates an independent copy.</summary>
    public new ZipArchiveWriterOptions Clone() => (ZipArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new ZipArchiveWriterOptions {
        Compression = Compression,
        DataDescriptors = DataDescriptors,
        Password = Password,
        Encryption = Encryption
    });
}

/// <summary>Writes ZIP archives (PKWARE APPNOTE 6.3.10) with stored, Deflate, bzip2, Zstandard or XZ members, UTF-8 names and ZIP64 when sizes
/// or offsets require it. With the default options the output depends only on the entries written: timestamps are fixed,
/// attributes are constant, no varying extra fields are written and Deflate output is the same on every platform.</summary>
/// <remarks>By default each member is compressed into a staging buffer (memory, then a private temporary file above 8 MiB) so its
/// local header carries exact sizes and checksums. The destination needs to be writable but not seekable.
/// Member names pass the same path checks as extraction.</remarks>
internal sealed partial class ZipArchiveWriter : ArchiveWriter {
    private const uint Max32 = 0xFFFFFFFF;
    private const ushort MadeBy = (3 << 8) | 63;
    // External attributes carry the Unix file type and permission bits in the high word (version made by: Unix).
    private static uint FileAttributes(int mode) => (uint)(0x8000 | mode) << 16;
    private static uint DirectoryAttributes(int mode) => (uint)(0x4000 | mode) << 16 | 0x10; // plus the MS-DOS directory bit
    private static uint LinkAttributes => (uint)(0xA000 | ArchiveWriteEntry.LinkMode) << 16;

    private readonly CountingStream _sink;
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly ZipArchiveWriterOptions _options;
    private readonly ArchiveCompressionLevel _compressionLevel;
    private readonly ArchivePaths _paths;
    private readonly string? _password;
    private readonly ZipCipher _cipher;
    private readonly List<CentralRecord> _records = new();
    private EntryStream? _open;
    // One of each serves every member in turn, because only one member is ever open.
    private readonly LittleEndianWriter _header = new();
    private ArchiveSpillStream? _staging;
    private ArchiveDeflateEncoder? _deflater;
    private ArchiveEncoderCache? _encoders;
    private byte[] _copyBuffer = Array.Empty<byte>();
    private bool _finished;
    private bool _faulted;
    private bool _disposed;
    // Split archives: the volume size, and the logical offset where each volume starts. Zero size means one file.
    private readonly long _volumeSize;
    private readonly List<long> _volumeStarts = new() { 0 };

    /// <summary>Starts an archive at the destination's current position.</summary>
    /// <param name="destination">Receives the archive.</param>
    /// <param name="options">Writer settings.</param>
    /// <param name="leaveOpen">Leaves the destination open after the writer is disposed.</param>
    /// <param name="volumeSize">Lays the archive out as a split ZIP whose volumes are at most this many bytes. The output is
    /// still one stream; <see cref="VolumeStarts"/> says where to cut it.</param>
    public ZipArchiveWriter(Stream destination, ZipArchiveWriterOptions? options = null, bool leaveOpen = false, long volumeSize = 0)
        : base(ArchiveFormat.Zip, options) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination; _leaveOpen = leaveOpen;
        _options = options ?? new ZipArchiveWriterOptions();
        _password = _options.Password;
        _cipher = ZipEncryption.WriterCipher(_options, nameof(options));
        _compressionLevel = _options.CompressionLevel;
        ValidateCompression(Method(_options.Compression, nameof(options)), nameof(options));
        _paths = _options.CreatePaths();
        _sink = new CountingStream(destination);
        _volumeSize = volumeSize;
        // The split-archive marker opens the first volume; offsets count it as part of that volume.
        if (_volumeSize > 0) new LittleEndianWriter().UInt32(SplitMarker).WriteTo(_sink);
    }

    /// <summary>The split-archive marker at the start of a split ZIP.</summary>
    internal const uint SplitMarker = 0x08074b50;
    /// <summary>The marker for a split archive that ended up in one volume.</summary>
    internal const uint SingleSegmentMarker = 0x30304b50;

    /// <summary>The logical offset where each volume starts, or null when the archive is not split.</summary>
    internal IReadOnlyList<long>? VolumeStarts => _volumeSize > 0 ? _volumeStarts.AsReadOnly() : null;

    /// <summary>Keeps a header of the given length inside one volume. Member data may cross volumes; a header that would
    /// not fit starts the next volume early, so that volume ends short.</summary>
    private void Fit(long length) {
        if (_volumeSize == 0) return;
        if (length > _volumeSize)
            throw new NotSupportedException("A ZIP header of " + length + " bytes does not fit in a volume of " + _volumeSize + " bytes.");
        long position = _sink.Position;
        while (position - _volumeStarts[_volumeStarts.Count - 1] >= _volumeSize)
            _volumeStarts.Add(_volumeStarts[_volumeStarts.Count - 1] + _volumeSize);
        if (position - _volumeStarts[_volumeStarts.Count - 1] + length > _volumeSize) _volumeStarts.Add(position);
    }

    /// <summary>The volume holding a logical offset, and the offset within it.</summary>
    private (int Disk, long Offset) Locate(long position) {
        int disk = _volumeStarts.Count - 1;
        while (_volumeStarts[disk] > position) disk--;
        return (disk, position - _volumeStarts[disk]);
    }

    /// <summary>Number of members written so far.</summary>
    public int Count => _records.Count;

    /// <summary>Opens a write stream for one file member. Dispose it to complete the member before adding another.</summary>
    public Stream CreateEntry(string path, DateTimeOffset? lastWriteTime = null, ArchiveCompression? compression = null) =>
        Begin(path, lastWriteTime, Method(compression, nameof(compression)), knownLength: null);

    /// <inheritdoc />
    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) =>
        AddFile(path, content, lastWriteTime, null, cancellationToken, FileAttributes(ArchiveWriteEntry.DefaultFileMode));

    /// <summary>Adds one file member with its own compression from the stream's current position to its end. The stream is left open.</summary>
    public void AddFile(string path, Stream content, ArchiveCompression compression, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) =>
        AddFile(path, content, lastWriteTime, Method(compression, nameof(compression)), cancellationToken,
            FileAttributes(ArchiveWriteEntry.DefaultFileMode));

    private void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime, ZipCompressionMethod? compression,
        CancellationToken cancellationToken, uint attributes) {
        ArgumentNullException.ThrowIfNull(content);
        long? length = content.CanSeek ? content.Length - content.Position : null;
        EntryStream entry = Begin(path, lastWriteTime, compression, length, attributes, cancellationToken);
        try {
            // One byte more than the content shows its end without another pass.
            int size = (int)Math.Min(CopyBytes, (length ?? CopyBytes) + 1);
            if (_copyBuffer.Length < size) _copyBuffer = new byte[size];
            byte[] buffer = _copyBuffer;
            int count = 0, read;
            while ((read = content.Read(buffer, count, buffer.Length - count)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                count += read;
                if (count < buffer.Length) continue;
                entry.Write(buffer, 0, count);
                count = 0;
            }
            cancellationToken.ThrowIfCancellationRequested();
            entry.WriteLast(buffer, count);
        } catch { Abort(entry); throw; }
        entry.Dispose();
    }

    /// <inheritdoc />
    internal void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) =>
        AddFile(path, content, lastWriteTime, null);

    /// <summary>Adds one file member with its own compression from memory.</summary>
    public void AddFile(string path, byte[] content, ArchiveCompression compression, DateTimeOffset? lastWriteTime = null) =>
        AddFile(path, content, lastWriteTime, Method(compression, nameof(compression)));

    private void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime, ZipCompressionMethod? compression,
        CancellationToken cancellationToken = default, uint? attributes = null) {
        ArgumentNullException.ThrowIfNull(content);
        EntryStream entry = Begin(path, lastWriteTime, compression, content.LongLength, attributes, cancellationToken);
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (!entry.TryHold(content, content.Length)) {
                for (int offset = 0, count; offset < content.Length; offset += count) {
                    cancellationToken.ThrowIfCancellationRequested();
                    count = Math.Min(CopyBytes, content.Length - offset);
                    entry.Write(content, offset, count);
                }
            }
        } catch { Abort(entry); throw; }
        entry.Dispose();
    }

    private const int CopyBytes = 81920;

    /// <summary>Adds an explicit directory member, written with a trailing '/'.</summary>
    internal void AddDirectory(string path, DateTimeOffset? lastWriteTime = null, int mode = ArchiveWriteEntry.DefaultDirectoryMode) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(path);
        string normalized = path.Replace('\\', '/').TrimEnd('/');
        _paths.AddDirectory(normalized);
        byte[] name = Encoding.UTF8.GetBytes(normalized + "/");
        var record = new CentralRecord(name, Flags(name, false), 0, Dos(lastWriteTime), true, _sink.Position) {
            ExternalAttributes = DirectoryAttributes(mode)
        };
        record.Complete(0, 0, 0);
        try { WriteLocalHeader(record); }
        catch { _faulted = true; throw; }
        _records.Add(record);
    }

    /// <summary>Adds one described entry.</summary>
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(entry);
        if (entry.IsDirectory) { AddDirectory(entry.Path, entry.LastWriteTime, entry.Mode); return; }
        ThrowIfUnavailable();
        if (entry.Kind == ArchiveEntryKind.HardLink) entry.ThrowIfLink("ZIP");
        if (entry.Kind == ArchiveEntryKind.SymbolicLink) {
            // Info-ZIP convention: a stored member whose content is the target text and whose Unix type is a link.
            AddFile(entry.Path, Encoding.UTF8.GetBytes(entry.LinkTarget!), entry.LastWriteTime, ZipCompressionMethod.Stored,
                cancellationToken, LinkAttributes);
            return;
        }
        ZipCompressionMethod? method = entry.Compression is { } compression ? Method(compression, nameof(entry)) : null;
        if (entry.Content is { } bytes) {
            AddFile(entry.Path, bytes, entry.LastWriteTime, method, cancellationToken, FileAttributes(entry.Mode));
            return;
        }
        using Stream content = entry.OpenContent();
        AddFile(entry.Path, content, entry.LastWriteTime, method, cancellationToken, FileAttributes(entry.Mode));
    }

    /// <summary>Writes the central directory and end records. Further additions are rejected. Dispose also finishes.</summary>
    private protected override void FinishCore() {
        if (_finished) return;
        ThrowIfUnavailable();
        _finished = true;
        _encoders = null;
        WriteEnd();
    }

    private void WriteEnd() {
        long start = -1;
        long lastDiskEntries = 0;
        var headerDisks = new List<int>(_records.Count);
        foreach (CentralRecord record in _records) {
            long position = WriteCentralHeader(record);
            if (start < 0) start = position;
            headerDisks.Add(Locate(position).Disk);
        }
        if (start < 0) start = _sink.Position;
        long size = _sink.Position - start;
        long count = _records.Count;
        // The end records stay together in the last volume.
        bool zip64 = NeedsZip64End(count, start, size);
        Fit((zip64 ? 76 : 0) + 22 + _comment.Length);
        int lastDisk = _volumeStarts.Count - 1;
        if (_volumeSize > 0 && lastDisk >= MaximumVolumes)
            throw new InvalidOperationException("A split ZIP holds at most " + MaximumVolumes + " volumes; choose a larger volume size.");
        foreach (int disk in headerDisks) if (disk == lastDisk) lastDiskEntries++;
        (int startDisk, long relativeStart) = Locate(start);
        zip64 |= relativeStart >= Max32;
        LittleEndianWriter writer = _header.Clear();
        if (zip64) {
            long zip64Offset = Locate(_sink.Position).Offset;
            writer.UInt32(0x06064b50).UInt64(44).UInt16(MadeBy).UInt16(45).UInt32((uint)lastDisk).UInt32((uint)startDisk)
                .UInt64((ulong)lastDiskEntries).UInt64((ulong)count).UInt64((ulong)size).UInt64((ulong)relativeStart);
            writer.UInt32(0x07064b50).UInt32((uint)lastDisk).UInt64((ulong)zip64Offset).UInt32((uint)lastDisk + 1);
        }
        writer.UInt32(0x06054b50).UInt16((ushort)lastDisk).UInt16((ushort)startDisk)
            .UInt16(lastDiskEntries >= 0xFFFF ? (ushort)0xFFFF : (ushort)lastDiskEntries).UInt16(count >= 0xFFFF ? (ushort)0xFFFF : (ushort)count)
            .UInt32(size >= Max32 ? Max32 : (uint)size).UInt32(relativeStart >= Max32 ? Max32 : (uint)relativeStart)
            .UInt16((ushort)_comment.Length).Bytes(_comment);
        writer.WriteTo(_sink);
        _sink.Flush();
    }

    /// <summary>The most volumes a split ZIP may have, matching what the readers open.</summary>
    internal const int MaximumVolumes = 999;

    private static bool NeedsZip64End(long count, long start, long size) => count >= 0xFFFF || start >= Max32 || size >= Max32;

    /// <summary>Completes any open member, finishes the archive and releases the destination unless it was left open.</summary>
    private protected override bool CoreFaulted => _faulted;

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (_disposed || !disposing) return;
        try {
            if (!_faulted && !Faulted) _open?.Dispose();
            FinishOnDispose();
        } finally {
            _disposed = true;
            _encoders = null;
            _staging?.Dispose();
            if (!_leaveOpen) _destination.Dispose();
        }
    }

    private EntryStream Begin(string path, DateTimeOffset? lastWriteTime, ZipCompressionMethod? compression, long? knownLength,
        uint? attributes = null, CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(path);
        ZipCompressionMethod method = compression ?? Method(_options.Compression, nameof(compression));
        ValidateCompression(method, nameof(compression));
        if (path.EndsWith("/", StringComparison.Ordinal) || path.EndsWith("\\", StringComparison.Ordinal))
            throw new ArgumentException("File member names cannot end with a separator; use AddDirectory.", nameof(path));
        string normalized = _paths.Add(path);
        byte[] name = Encoding.UTF8.GetBytes(normalized);
        if (name.Length > 0xFFFF) throw new ArgumentException("The member name exceeds 65,535 UTF-8 bytes.", nameof(path));
        if (knownLength == 0) method = ZipCompressionMethod.Stored;
        var record = new CentralRecord(name, Flags(name, _options.DataDescriptors), (ushort)method, Dos(lastWriteTime), false, _sink.Position) {
            ExternalAttributes = attributes ?? FileAttributes(ArchiveWriteEntry.DefaultFileMode)
        };
        if (_cipher != ZipCipher.None) {
            record.Cipher = _cipher;
            record.Flags |= 1;
        }
        Stream target = _options.DataDescriptors ? _sink : _staging ??= new ArchiveSpillStream();
        try {
            if (_options.DataDescriptors) {
                record.Zip64 = NeedsZip64Descriptor(method, knownLength);
                // XZ uses Store for an empty member, so wait for the first write or completion.
                if (method != ZipCompressionMethod.Xz) WriteLocalHeader(record);
            }
            _open = new EntryStream(this, record, target, knownLength, cancellationToken);
            return _open;
        } catch {
            _faulted = true;
            throw;
        }
    }

    private bool NeedsZip64Descriptor(ZipCompressionMethod method, long? knownLength) {
        // The margin covers the raw fallback overhead of both Zstandard and the 64 KiB XZ chunks.
        if (knownLength >= 0xFF000000L) return true;
        // Bzip2 has no raw fallback. Its packed size can exceed that margin even for known ZIP32 input sizes, and
        // encryption adds up to 28 bytes.
        return method == ZipCompressionMethod.BZip2 && knownLength is > 0
            && BZip2WriteStream.MaximumEncodedSize((uint)knownLength.Value, _compressionLevel) >= Max32 - (_cipher == ZipCipher.None ? 0 : 28);
    }

    /// <summary>Abandons a member whose content could not be read. The archive stays without a central directory,
    /// so readers reject it instead of seeing a truncated member as complete.</summary>
    private void Abort(EntryStream entry) {
        if (_faulted) return;
        _faulted = true; _open = null;
        entry.Abandon();
        _staging?.Dispose();
    }

    private ArchiveEncoderCache Encoders => _encoders ??= new ArchiveEncoderCache();

    private void Complete(EntryStream entry) {
        _open = null;
        try {
            CompleteCore(entry);
        } catch {
            // A member that could not be written leaves the archive without a central directory, like a failed source.
            _faulted = true;
            _staging?.Dispose();
            throw;
        }
    }

    private void CompleteCore(EntryStream entry) {
        CentralRecord record = entry.Record;
        bool usesDescriptor = (record.Flags & 8) != 0;
        if (usesDescriptor) {
            long compressed = _sink.Position - record.DataStart;
            record.Complete(entry.WrittenCrc, compressed, entry.Uncompressed);
            if (!record.Zip64 && (compressed >= Max32 || entry.Uncompressed >= Max32))
                throw new IOException("A streamed ZIP member of unknown length exceeded 4 GiB; write it without data descriptors.");
            LittleEndianWriter writer = _header.Clear().UInt32(0x08074b50).UInt32(entry.WrittenCrc);
            if (record.Zip64) writer.UInt64((ulong)compressed).UInt64((ulong)entry.Uncompressed);
            else writer.UInt32((uint)compressed).UInt32((uint)entry.Uncompressed);
            Fit(writer.Length);
            writer.WriteTo(_sink);
        } else {
            var staged = (ArchiveSpillStream)entry.Target;
            if (entry.Uncompressed == 0 && !record.Aes && record.Method == (ushort)ZipCompressionMethod.Deflate) record.Method = 0;
            long compressed = record.Method == 0 && entry.Uncompressed == 0 && !record.Aes ? 0 : entry.Held?.Count ?? staged.Length;
            if (record.Cipher == ZipCipher.ZipCrypto) compressed += ZipEncryption.ZipCryptoHeaderLength;
            record.Complete(entry.WrittenCrc, compressed, entry.Uncompressed);
            record.Zip64 = compressed >= Max32 || entry.Uncompressed >= Max32;
            WriteLocalHeader(record);
            if (record.Cipher == ZipCipher.ZipCrypto) entry.WriteZipCrypto(_sink);
            else if (entry.Held is { } held) _sink.Write(held.Array!, held.Offset, held.Count);
            else if (compressed > 0) staged.CopyTo(_sink, CancellationToken.None);
            staged.Reset();
        }
        _records.Add(record);
    }

    private void WriteLocalHeader(CentralRecord record) {
        bool descriptor = (record.Flags & 0x0008) != 0;
        LittleEndianWriter writer = _header.Clear().UInt32(0x04034b50).UInt16(VersionNeeded(record)).UInt16(record.Flags)
            .UInt16(record.HeaderMethod).UInt16(record.Time).UInt16(record.Date);
        if (descriptor) writer.UInt32(0).UInt32(record.Zip64 ? Max32 : 0).UInt32(record.Zip64 ? Max32 : 0);
        else writer.UInt32(record.Crc32).UInt32(record.Zip64 ? Max32 : (uint)record.Compressed).UInt32(record.Zip64 ? Max32 : (uint)record.Uncompressed);
        writer.UInt16((ushort)record.Name.Length).UInt16((ushort)((record.Zip64 ? 20 : 0) + record.AesExtraSize)).Bytes(record.Name);
        if (record.Zip64) writer.UInt16(1).UInt16(16).UInt64(descriptor ? 0 : (ulong)record.Uncompressed).UInt64(descriptor ? 0 : (ulong)record.Compressed);
        if (record.Aes) ZipEncryption.WriteAesExtra(writer, record.Method);
        Fit(writer.Length);
        record.Offset = _sink.Position;
        writer.WriteTo(_sink);
        record.DataStart = _sink.Position;
    }

    /// <summary>Writes one central directory header and returns where it starts.</summary>
    private long WriteCentralHeader(CentralRecord record) {
        if (record.RawHeader != null) {
            long raw = _sink.Position;
            _sink.Write(record.RawHeader, 0, record.RawHeader.Length);
            return raw;
        }
        (int disk, long offset) = Locate(record.Offset);
        bool offset64 = offset >= Max32;
        int extra = (record.Zip64 ? 16 : 0) + (offset64 ? 8 : 0);
        LittleEndianWriter writer = _header.Clear().UInt32(0x02014b50).UInt16(MadeBy).UInt16(VersionNeeded(record)).UInt16(record.Flags)
            .UInt16(record.HeaderMethod).UInt16(record.Time).UInt16(record.Date).UInt32(record.Crc32)
            .UInt32(record.Zip64 ? Max32 : (uint)record.Compressed).UInt32(record.Zip64 ? Max32 : (uint)record.Uncompressed)
            .UInt16((ushort)record.Name.Length).UInt16((ushort)((extra == 0 ? 0 : extra + 4) + record.AesExtraSize)).UInt16(0).UInt16((ushort)disk).UInt16(0)
            .UInt32(record.ExternalAttributes).UInt32(offset64 ? Max32 : (uint)offset)
            .Bytes(record.Name);
        if (extra != 0) {
            writer.UInt16(1).UInt16((ushort)extra);
            if (record.Zip64) writer.UInt64((ulong)record.Uncompressed).UInt64((ulong)record.Compressed);
            if (offset64) writer.UInt64((ulong)offset);
        }
        if (record.Aes) ZipEncryption.WriteAesExtra(writer, record.Method);
        Fit(writer.Length);
        long start = _sink.Position;
        writer.WriteTo(_sink);
        return start;
    }

    private static ushort VersionNeeded(CentralRecord record) =>
        record.Method == ZipEncryption.Zstandard ? (ushort)63
            : record.Aes ? (ushort)51 : record.Method == ZipEncryption.BZip2 ? (ushort)46 : record.Zip64 || record.Offset >= Max32 ? (ushort)45
            : (record.Method is 8 or ZipEncryption.Xz) || record.IsDirectory || record.Cipher == ZipCipher.ZipCrypto ? (ushort)20 : (ushort)10;

    private static ZipCompressionMethod? Method(ArchiveCompression? compression, string argument) =>
        compression == null ? null : Method(compression.Value, argument);

    internal static ZipCompressionMethod Method(ArchiveCompression compression, string argument) => compression switch {
        ArchiveCompression.Stored => ZipCompressionMethod.Stored,
        ArchiveCompression.Deflate => ZipCompressionMethod.Deflate,
        ArchiveCompression.BZip2 => ZipCompressionMethod.BZip2,
        ArchiveCompression.Zstandard => ZipCompressionMethod.Zstandard,
        ArchiveCompression.Xz => ZipCompressionMethod.Xz,
        _ => throw new ArgumentOutOfRangeException(argument, "ZIP writing supports Stored, Deflate, BZip2, Zstandard and Xz compression.")
    };

    private void ValidateCompression(ZipCompressionMethod method, string argument) {
        if (method is not (ZipCompressionMethod.Stored or ZipCompressionMethod.Deflate or ZipCompressionMethod.BZip2 or ZipCompressionMethod.Zstandard or ZipCompressionMethod.Xz))
            throw new ArgumentOutOfRangeException(argument, "Unsupported ZIP compression method.");
    }

    private static ushort Flags(byte[] name, bool descriptor) {
        ushort flags = descriptor ? (ushort)0x0008 : (ushort)0;
        foreach (byte value in name) if (value > 127) return (ushort)(flags | 0x0800);
        return flags;
    }

    private (ushort Time, ushort Date) Dos(DateTimeOffset? lastWriteTime) =>
        ArchiveTimestamp.WriteDos(_options.Resolve(lastWriteTime));

    private void ThrowIfUnavailable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ZipArchiveWriter));
        if (_faulted) throw new InvalidOperationException("A previous member failed; the ZIP archive is incomplete.");
        if (_finished) throw new InvalidOperationException("The ZIP archive is already finished.");
        if (_open != null) throw new InvalidOperationException("Dispose the open member stream before adding another member.");
    }

    private sealed class CentralRecord {
        internal CentralRecord(byte[] name, ushort flags, ushort method, (ushort Time, ushort Date) dos, bool directory, long offset) {
            Name = name; Flags = flags; Method = method; Time = dos.Time; Date = dos.Date; IsDirectory = directory; Offset = offset;
        }
        internal byte[]? RawHeader { get; set; }
        internal byte[] Name { get; }
        internal ushort Flags { get; set; }
        internal ZipCipher Cipher { get; set; }
        internal bool Aes => Cipher == ZipCipher.WinZipAes;
        internal int AesExtraSize => Aes ? 11 : 0;
        internal ushort HeaderMethod => Aes ? ZipEncryption.AesMethod : Method;
        internal ushort Method { get; set; }
        internal ushort Time { get; }
        internal ushort Date { get; }
        internal bool IsDirectory { get; }
        internal uint ExternalAttributes { get; set; }
        internal long Offset { get; set; }
        internal long DataStart { get; set; }
        internal bool Zip64 { get; set; }
        internal uint Crc32 { get; private set; }
        internal long Compressed { get; private set; }
        internal long Uncompressed { get; private set; }
        internal void Complete(uint crc, long compressed, long uncompressed) { Crc32 = crc; Compressed = compressed; Uncompressed = uncompressed; }
    }

    private sealed class EntryStream : Stream {
        private readonly ZipArchiveWriter _owner;
        private ArchiveDeflateEncoder? _encoder;
        private Stream? _framed;
        private readonly CancellationToken _cancellationToken;
        private Stream? _encrypted;
        private ZipEncryption.ZipCryptoKeys _stagingKeys;
        private uint _crc = OfficeCrc32.Begin();
        private bool _closed;
        private readonly long? _knownLength;
        internal EntryStream(ZipArchiveWriter owner, CentralRecord record, Stream target, long? knownLength, CancellationToken cancellationToken) {
            _knownLength = knownLength;
            _owner = owner; Record = record; Target = target;
            _cancellationToken = cancellationToken;
            // The local header of a streamed XZ member waits for the first byte, because an empty one is stored.
            if (record.Method != ZipEncryption.Xz || (record.Flags & 8) == 0) StartEncryption();
            try {
                _framed = record.Method switch {
                    ZipEncryption.BZip2 => new BZip2WriteStream(_encrypted ?? target, leaveOpen: true, owner._compressionLevel, cancellationToken, owner.Encoders),
                    ZipEncryption.Zstandard => new ZstandardWriteStream(_encrypted ?? target, leaveOpen: true, owner._compressionLevel, owner._options.Parts, cancellationToken, encoders: owner.Encoders),
                    _ => null
                };
            } catch {
                _encrypted?.Dispose();
                throw;
            }
        }

        /// <summary>Writes the local header a streamed XZ member waited for, and the encryption header that follows it.</summary>
        private void WritePendingHeader() {
            if ((Record.Flags & 8) == 0) return;
            _owner.WriteLocalHeader(Record);
            StartEncryption();
        }

        private void StartEncryption() {
            if (Record.Aes) {
                _encrypted = new ZipEncryption.WinZipAesOutput(Target, _owner._password!);
            } else if (Record.Cipher == ZipCipher.ZipCrypto) {
                if (Target is ArchiveSpillStream) {
                    // The encryption header repeats a CRC byte that is only known at the end. Until then the content is
                    // staged under a random key, so it never reaches a temporary file unencrypted.
                    _stagingKeys = ZipEncryption.ZipCryptoKeys.CreateRandom();
                    _encrypted = new ZipEncryption.ZipCryptoOutput(Target, _stagingKeys);
                } else {
                    // The CRC follows the data, so the header repeats the high byte of the modification time instead.
                    _encrypted = new ZipEncryption.ZipCryptoOutput(Target, _owner._password!, (byte)(Record.Time >> 8));
                }
            }
        }
        internal CentralRecord Record { get; }
        internal Stream Target { get; }
        internal long Uncompressed { get; private set; }
        /// <summary>The whole content of a stored member, kept where the caller has it instead of being staged.</summary>
        internal ArraySegment<byte>? Held { get; private set; }
        internal uint WrittenCrc => Record.Aes ? 0 : OfficeCrc32.Complete(_crc);
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => !_closed;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => Uncompressed; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) {
            if (_closed) throw new ObjectDisposedException(nameof(EntryStream));
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
            if (count == 0) return;
            if (!Record.Aes) _crc = OfficeCrc32.Append(_crc, buffer, offset, count);
            Uncompressed += count;
            try {
                if (Record.Method == ZipEncryption.Xz && _framed == null) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    WritePendingHeader();
                    _framed = new XzWriteStream(_encrypted ?? Target, leaveOpen: true, _owner._compressionLevel, _cancellationToken, _owner._options.Parts,
                        _knownLength ?? long.MaxValue, _owner.Encoders);
                }
                if (Record.Method == (ushort)ZipCompressionMethod.Deflate) Deflater().Write(buffer, offset, count);
                else (_framed ?? _encrypted ?? Target).Write(buffer, offset, count);
            } catch {
                _owner.Abort(this);
                throw;
            }
        }
        /// <summary>Writes the end of content that the caller read into its own buffer.</summary>
        internal void WriteLast(byte[] buffer, int count) {
            if (Uncompressed != 0 || !TryHold(buffer, count)) Write(buffer, 0, count);
        }

        /// <summary>Writes a staged member as its ZipCrypto header and ciphertext.</summary>
        internal void WriteZipCrypto(Stream destination) {
            using var output = new ZipEncryption.ZipCryptoOutput(destination, _owner._password!, (byte)(Record.Crc32 >> 24));
            if (Held is { } held) output.Write(held.Array!, held.Offset, held.Count);
            else if (Target.Length > 0) ZipEncryption.CopyDecrypted((ArchiveSpillStream)Target, _stagingKeys, output);
        }

        /// <summary>Takes a stored member's whole content without copying it. The buffer has to stay unchanged until the
        /// member is completed.</summary>
        internal bool TryHold(byte[] content, int count) {
            if (count == 0 || Record.Method != (ushort)ZipCompressionMethod.Stored || Record.Aes || Target is not ArchiveSpillStream)
                return false;
            _crc = OfficeCrc32.Append(_crc, content, 0, count);
            Uncompressed = count;
            Held = new ArraySegment<byte>(content, 0, count);
            return true;
        }

        private ArchiveDeflateEncoder Deflater() {
            if (_encoder != null) return _encoder;
            Stream target = _encrypted ?? Target;
            if (_owner._deflater == null) _owner._deflater = new ArchiveDeflateEncoder(target, _owner._compressionLevel);
            else _owner._deflater.Restart(target);
            return _encoder = _owner._deflater;
        }

        internal void Abandon() {
            _closed = true;
            if (_framed is BZip2WriteStream bzip2) bzip2.Abort();
            else if (_framed is ZstandardWriteStream zstandard) zstandard.Abort();
            else if (_framed is XzWriteStream xz) xz.Abort();
            _framed?.Dispose();
            _encrypted?.Dispose();
        }
        protected override void Dispose(bool disposing) {
            if (disposing && !_closed) {
                _closed = true;
                try {
                    if (Record.Method == ZipEncryption.Xz && Uncompressed == 0) {
                        Record.Method = (ushort)ZipCompressionMethod.Stored;
                        Record.Zip64 = false;
                        WritePendingHeader();
                    }
                    bool emptyStaged = Uncompressed == 0 && Target is ArchiveSpillStream && !Record.Aes;
                    if (Record.Method == (ushort)ZipCompressionMethod.Deflate && !emptyStaged) Deflater().Finish();
                    _framed?.Dispose();
                    (_encrypted as ZipEncryption.WinZipAesOutput)?.Finish();
                } catch {
                    _owner.Abort(this);
                    throw;
                }
                _encrypted?.Dispose();
                _owner.Complete(this);
            }
            base.Dispose(disposing);
        }
    }

    private sealed class CountingStream : Stream {
        private readonly Stream _inner;
        internal CountingStream(Stream inner) => _inner = inner;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get; set; }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) { _inner.Write(buffer, offset, count); Position += count; }
    }
}
