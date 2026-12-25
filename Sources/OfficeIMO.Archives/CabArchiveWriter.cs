using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

/// <summary>Settings for writing a cabinet with <see cref="ArchiveWriter.Create(Stream, ArchiveFormat, ArchiveWriterOptions?)"/>.
/// CAB stores DOS timestamps with two-second precision and no Unix permissions.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CabArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>Folder compression: <see cref="ArchiveCompression.MsZip"/>, the default, or <see cref="ArchiveCompression.Lzx"/>.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.MsZip;

    /// <summary>Creates an independent copy.</summary>
    public new CabArchiveWriterOptions Clone() => (CabArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new CabArchiveWriterOptions { Compression = Compression });

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (Compression is not (ArchiveCompression.MsZip or ArchiveCompression.Lzx))
            throw new ArgumentOutOfRangeException(nameof(Compression), "CAB archives use MSZIP or LZX compression.");
    }
}

/// <summary>Creates a deterministic, standalone Microsoft cabinet with one folder.</summary>
/// <remarks>Member order follows the source sequence. Cabinet members are files, with portable relative names
/// containing up to 255 UTF-8 bytes. File sources are consumed once and compressed into private staging storage
/// before the destination receives any data.</remarks>
internal sealed class CabArchiveWriter : ArchiveWriter {
    private const int FileTableOffset = 36 + 8; // CFHEADER + CFFOLDER
    private const int FrameSize = OfficeMsZipDecoder.WindowBytes;
    private const int MaximumFolderBytes = ushort.MaxValue * FrameSize;
    // Windows expand and libarchive require the terminating NUL to fit within 256 bytes.
    private const int MaximumNameBytes = 255;
    private static readonly UTF8Encoding NameEncoding = new(false, true);

    private readonly ArchiveWriteBuffer _buffer;
    private readonly ArchivePaths _names;
    private int _count;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Complete"/> or Dispose; file content is copied when it is added.</summary>
    public CabArchiveWriter(Stream destination, CabArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.Cab, options) {
        CabArchiveWriterOptions settings = options ?? new CabArchiveWriterOptions();
        _names = settings.CreatePaths();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            Write(output, entries, ValidateOptions(settings), settings.CompressionLevel, CancellationToken.None, CancellationToken.None),
            (_, totalBytes) => {
                if (totalBytes > MaximumFolderBytes) throw new InvalidDataException("The files exceed the CAB folder size limit.");
            });
    }

    /// <inheritdoc />
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) {
        CheckMember(_names, entry, _count);
        _buffer.Add(entry, cancellationToken);
        _count++;
    }

    /// <inheritdoc />
    internal void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) {
        ArgumentNullException.ThrowIfNull(content);
        _buffer.Add(ArchiveWriteEntry.File(path, content, lastWriteTime), default);
    }

    /// <inheritdoc />
    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) => _buffer.AddFile(path, content, lastWriteTime, cancellationToken);

    /// <inheritdoc />
    internal void AddDirectory(string path, DateTimeOffset? lastWriteTime = null) =>
        _buffer.Add(ArchiveWriteEntry.Directory(path, lastWriteTime), default);

    /// <inheritdoc />
    private protected override void FinishCore() => _buffer.Finish();

    /// <inheritdoc />
    private protected override bool CoreFaulted => _buffer.Faulted;

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (!disposing) return;
        try {
            FinishOnDispose();
        } finally {
            _buffer.Dispose();
        }
    }

    private static CabArchiveWriterOptions ValidateOptions(CabArchiveWriterOptions? options) {
        return options ?? new CabArchiveWriterOptions();
    }

    private static void Write(Stream destination, IEnumerable<ArchiveWriteEntry> entries, CabArchiveWriterOptions options,
        ArchiveCompressionLevel level, CancellationToken token, CancellationToken publicationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(entries);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        token.ThrowIfCancellationRequested();
        List<Member> members = PrepareMembers(entries, options, token);

        using var fileTable = new MemoryStream();
        using var fileRecords = new BinaryWriter(fileTable, Encoding.UTF8, leaveOpen: true);
        using var folder = new Folder(options.Compression, level);
        foreach (Member member in members) {
            token.ThrowIfCancellationRequested();
            int offset = folder.ExpandedBytes;
            using (Stream source = member.Source.OpenContent()) {
                folder.Append(source, member.Source.Path, token);
            }
            fileRecords.Write((uint)(folder.ExpandedBytes - offset)); // cbFile
            fileRecords.Write((uint)offset); // uoffFolderStart
            fileRecords.Write((ushort)0); // iFolder
            fileRecords.Write(member.Date);
            fileRecords.Write(member.Time);
            fileRecords.Write(member.Attributes);
            fileRecords.Write(member.Name);
            fileRecords.Write((byte)0);
        }
        folder.Finish();
        uint folderOffset = (uint)(FileTableOffset + fileTable.Length);
        long cabinetSize = folderOffset + folder.EncodedBytes;
        if (cabinetSize > int.MaxValue) throw new InvalidDataException("The encoded cabinet exceeds the CAB size limit.");

        token.ThrowIfCancellationRequested();
        WriteHeader(destination, (uint)cabinetSize, (ushort)members.Count, folderOffset, (ushort)folder.FrameCount, folder.Type);
        fileTable.WriteTo(destination);
        folder.CopyTo(destination, publicationToken);
    }

    /// <summary>Checks one member against what a cabinet can hold and returns its encoded name.</summary>
    private static byte[] CheckMember(ArchivePaths paths, ArchiveWriteEntry entry, int count) {
        if (count == ushort.MaxValue) throw new InvalidDataException("A cabinet supports up to 65,535 files.");
        if (entry.IsDirectory)
            throw new NotSupportedException("CAB stores files. Use relative member paths to represent directories.");
        entry.ThrowIfLink("CAB");
        if (entry.UnixMode != null)
            throw new NotSupportedException("CAB creation does not store Unix permissions.");
        string path = paths.Add(entry.Path).Replace('/', '\\');
        byte[] name = NameEncoding.GetBytes(path);
        if (name.Length > MaximumNameBytes)
            throw new InvalidDataException("A CAB member name exceeds 255 encoded bytes: " + entry.Path);
        return name;
    }

    private static List<Member> PrepareMembers(IEnumerable<ArchiveWriteEntry> entries, CabArchiveWriterOptions options,
        CancellationToken token) {
        var members = new List<Member>();
        ArchivePaths paths = options.CreatePaths();
        long knownBytes = 0;
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            byte[] name = CheckMember(paths, entry, members.Count);
            ushort attributes = name.Any(value => value > 0x7F) ? (ushort)0x00A0 : (ushort)0x0020;
            (ushort time, ushort date) = ArchiveTimestamp.WriteDos(options.Resolve(entry.LastWriteTime));
            members.Add(new Member(entry, name, date, time, attributes));
            knownBytes += entry.KnownLength ?? 0;
            if (knownBytes > MaximumFolderBytes) throw new InvalidDataException("The files exceed the CAB folder size limit.");
        }
        if (members.Count == 0) throw new ArgumentException("A cabinet must contain at least one file.", nameof(entries));
        return members;
    }

    private static void WriteHeader(Stream destination, uint cabinetSize, ushort fileCount, uint folderOffset, ushort frameCount, ushort type) {
        using var writer = new BinaryWriter(destination, Encoding.UTF8, leaveOpen: true);
        writer.Write(0x4643534Du); // MSCF
        writer.Write(0u); // reserved1
        writer.Write(cabinetSize);
        writer.Write(0u); // reserved2
        writer.Write((uint)FileTableOffset);
        writer.Write(0u); // reserved3
        writer.Write((byte)3); // minor version
        writer.Write((byte)1); // major version
        writer.Write((ushort)1); // cFolders
        writer.Write(fileCount);
        writer.Write((ushort)0); // flags
        writer.Write((ushort)0); // setID
        writer.Write((ushort)0); // iCabinet
        writer.Write(folderOffset);
        writer.Write(frameCount);
        writer.Write(type); // CFFOLDER.typeCompress
    }

    private sealed record Member(ArchiveWriteEntry Source, byte[] Name, ushort Date, ushort Time, ushort Attributes);

    private sealed class Folder : IDisposable {
        private readonly ArchiveSpillStream _encoded = new();
        private readonly MemoryStream _payload = new(FrameSize + 32);
        private readonly ArchiveDeflateEncoder? _deflater;
        private readonly CabLzxEncoder? _lzx;
        private readonly byte[] _plain = new byte[FrameSize];
        private readonly byte[] _frameHeader = new byte[8];
        private int _pending;

        internal Folder(ArchiveCompression compression, ArchiveCompressionLevel level) {
            if (compression == ArchiveCompression.Lzx) _lzx = new CabLzxEncoder(_payload);
            else _deflater = new ArchiveDeflateEncoder(_payload, level);
        }

        internal ushort Type => _lzx == null ? (ushort)1 : (ushort)0x0F03; // LZX, log2(window) = 15

        internal int ExpandedBytes { get; private set; }
        internal int FrameCount { get; private set; }
        internal long EncodedBytes => _encoded.Length;

        internal void Append(Stream source, string name, CancellationToken token) {
            if (!source.CanRead) throw new ArgumentException("A readable stream is required for CAB member " + name, nameof(source));
            while (true) {
                token.ThrowIfCancellationRequested();
                int read = source.Read(_plain, _pending, FrameSize - _pending);
                if (read == 0) return;
                if (read > MaximumFolderBytes - ExpandedBytes)
                    throw new InvalidDataException("The files exceed the CAB folder size limit.");
                ExpandedBytes += read;
                _pending += read;
                if (_pending == FrameSize) WriteFrame();
            }
        }

        internal void Finish() {
            if (_pending != 0) WriteFrame();
        }

        internal void CopyTo(Stream destination, CancellationToken token) => _encoded.CopyTo(destination, token);

        private void WriteMsZip(ArchiveDeflateEncoder deflater) {
            _payload.WriteByte(0x43);
            _payload.WriteByte(0x4B);
            if (FrameCount != 0) deflater.Restart();
            deflater.Write(_plain, 0, _pending);
            deflater.Finish();

            // MSZIP permits a stored Deflate block. Use it when the encoder's block splits cost more.
            if (_payload.Length > _pending + 7) {
                _payload.SetLength(2);
                _payload.WriteByte(1); // final, uncompressed RFC 1951 block
                WriteStoredLength(_payload, (ushort)_pending);
                WriteStoredLength(_payload, unchecked((ushort)~_pending));
                _payload.Write(_plain, 0, _pending);
            }
        }

        private void WriteFrame() {
            _payload.SetLength(0);
            if (_lzx != null) _lzx.WriteFrame(_plain, _pending, FrameCount == 0);
            else WriteMsZip(_deflater!);

            int payloadLength = (int)_payload.Length;
            byte[] payload = _payload.GetBuffer();
            Put16(_frameHeader, 4, (ushort)payloadLength);
            Put16(_frameHeader, 6, (ushort)_pending);
            uint checksum = OfficeCabinetChecksum.Compute(payload, 0, payloadLength);
            checksum = OfficeCabinetChecksum.Compute(_frameHeader, 4, 4, checksum);
            Put16(_frameHeader, 0, (ushort)checksum);
            Put16(_frameHeader, 2, (ushort)(checksum >> 16));
            _encoded.Write(_frameHeader, 0, _frameHeader.Length);
            _encoded.Write(payload, 0, payloadLength);
            FrameCount++;
            _pending = 0;
        }

        private static void Put16(byte[] bytes, int offset, ushort value) {
            bytes[offset] = (byte)value;
            bytes[offset + 1] = (byte)(value >> 8);
        }

        private static void WriteStoredLength(Stream stream, ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        public void Dispose() {
            _payload.Dispose();
            _encoded.Dispose();
        }
    }
}
