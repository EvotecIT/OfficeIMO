using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

/// <summary>Settings for a single MSZIP cabinet. CAB stores DOS timestamps with two-second precision.
/// Unix execute permissions cannot be carried by this writer.</summary>
public sealed class CabArchiveWriterOptions : ArchiveWriterOptions {
}

/// <summary>Creates a deterministic, standalone Microsoft cabinet with one MSZIP folder.</summary>
/// <remarks>Member order follows the source sequence. Cabinet members are files, with portable relative names
/// containing up to 255 UTF-8 bytes. File sources are consumed once and compressed into private staging storage
/// before the destination receives any data.</remarks>
public sealed class CabArchiveWriter : ArchiveWriter {
    private const int FileTableOffset = 36 + 8; // CFHEADER + CFFOLDER
    private const int FrameSize = OfficeMsZipDecoder.WindowBytes;
    private const int MaximumFolderBytes = ushort.MaxValue * FrameSize;
    // Windows expand and libarchive require the terminating NUL to fit within 256 bytes.
    private const int MaximumNameBytes = 255;
    private static readonly UTF8Encoding NameEncoding = new(false, true);

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="Finish"/> or Dispose; file content is copied when it is added.</summary>
    public CabArchiveWriter(Stream destination, CabArchiveWriterOptions? options = null, bool leaveOpen = false) {
        CabArchiveWriterOptions settings = options ?? new CabArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            Write(output, entries, ValidateOptions(settings), settings.CompressionLevel, CancellationToken.None, CancellationToken.None),
            (_, totalBytes) => {
                if (totalBytes > MaximumFolderBytes) throw new InvalidDataException("The files exceed the CAB folder size limit.");
            });
    }

    /// <inheritdoc />
    public override void Add(ArchiveWriteEntry entry, CancellationToken cancellationToken = default) => _buffer.Add(entry, cancellationToken);

    /// <inheritdoc />
    public override void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) {
        ArgumentNullException.ThrowIfNull(content);
        _buffer.Add(ArchiveWriteEntry.File(path, content, lastWriteTime), default);
    }

    /// <inheritdoc />
    public override void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) => _buffer.AddFile(path, content, lastWriteTime, cancellationToken);

    /// <inheritdoc />
    public override void AddDirectory(string path, DateTimeOffset? lastWriteTime = null) =>
        _buffer.Add(ArchiveWriteEntry.Directory(path, lastWriteTime), default);

    /// <inheritdoc />
    public override void Finish() => _buffer.Finish();

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (disposing) _buffer.Dispose();
    }

    /// <summary>Writes to the current position of a writable stream and leaves it open. The stream need not seek.
    /// Cancellation is checked before publication. Once writing begins, an I/O failure can leave a partial write
    /// on the caller-owned stream.</summary>
    public static void Create(Stream destination, IEnumerable<ArchiveWriteEntry> entries,
        CabArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        CabArchiveWriterOptions settings = ValidateOptions(options);
        Write(destination, entries, settings, settings.CompressionLevel, cancellationToken, CancellationToken.None);
    }

    /// <summary>Atomically creates a cabinet at a new path. An existing destination causes an I/O error.</summary>
    public static void Create(string destinationPath, IEnumerable<ArchiveWriteEntry> entries,
        CabArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        string target = GetTargetPath(destinationPath);
        CabArchiveWriterOptions settings = ValidateOptions(options);
        WriteFile(target, entries, settings, cancellationToken);
    }

    /// <summary>Writes directory files in ordinal relative-path order. Empty directories are not recorded.</summary>
    public static void CreateFromDirectory(string sourceDirectory, Stream destination,
        CabArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        CabArchiveWriterOptions settings = ValidateOptions(options);
        Create(destination, DirectoryFiles(sourceDirectory, settings, cancellationToken), settings, cancellationToken);
    }

    /// <summary>Atomically writes directory files in ordinal relative-path order to a new cabinet path.
    /// Empty directories are not recorded.</summary>
    public static void CreateFromDirectory(string sourceDirectory, string destinationPath,
        CabArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        string target = GetTargetPath(destinationPath);
        CabArchiveWriterOptions settings = ValidateOptions(options);
        WriteFile(target, DirectoryFiles(sourceDirectory, settings, cancellationToken), settings, cancellationToken);
    }

    private static string GetTargetPath(string destinationPath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        return Path.GetFullPath(destinationPath);
    }

    private static void WriteFile(string target, IEnumerable<ArchiveWriteEntry> entries, CabArchiveWriterOptions options,
        CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        ArchiveCompressionLevel level = options.CompressionLevel;
        OfficeFileCommit.Write(target, destination => Write(destination, entries, options, level, token, token),
            token, OfficeFileCommit.ConflictPolicy.FailIfExists);
    }

    private static CabArchiveWriterOptions ValidateOptions(CabArchiveWriterOptions? options) {
        options ??= new CabArchiveWriterOptions();
        if (options.PreserveUnixExecutePermissions)
            throw new NotSupportedException("CAB creation does not preserve Unix execute permissions.");
        return options;
    }

    private static IEnumerable<ArchiveWriteEntry> DirectoryFiles(string sourceDirectory, CabArchiveWriterOptions options,
        CancellationToken token) => ArchiveWriteSource.FromDirectory(sourceDirectory, options, token).Where(entry => !entry.IsDirectory);

    private static void Write(Stream destination, IEnumerable<ArchiveWriteEntry> entries, CabArchiveWriterOptions options,
        ArchiveCompressionLevel level, CancellationToken token, CancellationToken publicationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(entries);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        token.ThrowIfCancellationRequested();
        List<Member> members = PrepareMembers(entries, options, token);

        using var fileTable = new MemoryStream();
        using var fileRecords = new BinaryWriter(fileTable, Encoding.UTF8, leaveOpen: true);
        using var folder = new MsZipFolder(level);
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
        WriteHeader(destination, (uint)cabinetSize, (ushort)members.Count, folderOffset, (ushort)folder.FrameCount);
        fileTable.WriteTo(destination);
        folder.CopyTo(destination, publicationToken);
    }

    private static List<Member> PrepareMembers(IEnumerable<ArchiveWriteEntry> entries, CabArchiveWriterOptions options,
        CancellationToken token) {
        var members = new List<Member>();
        ArchivePaths paths = options.CreatePaths();
        long knownBytes = 0;
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            if (members.Count == ushort.MaxValue) throw new InvalidDataException("A cabinet supports up to 65,535 files.");
            if (entry.IsDirectory)
                throw new NotSupportedException("CAB stores files. Use relative member paths to represent directories.");
            if (entry.UnixExecuteBits != 0)
                throw new NotSupportedException("CAB creation does not preserve Unix execute permissions.");
            string path = paths.Add(entry.Path).Replace('/', '\\');
            byte[] name = NameEncoding.GetBytes(path);
            if (name.Length > MaximumNameBytes)
                throw new InvalidDataException("A CAB member name exceeds 255 encoded bytes: " + entry.Path);
            ushort attributes = name.Any(value => value > 0x7F) ? (ushort)0x00A0 : (ushort)0x0020;
            (ushort time, ushort date) = ArchiveTimestamp.WriteDos(options.Resolve(entry.LastWriteTime));
            members.Add(new Member(entry, name, date, time, attributes));
            knownBytes += entry.KnownLength ?? 0;
            if (knownBytes > MaximumFolderBytes) throw new InvalidDataException("The files exceed the CAB folder size limit.");
        }
        if (members.Count == 0) throw new ArgumentException("A cabinet must contain at least one file.", nameof(entries));
        return members;
    }

    private static void WriteHeader(Stream destination, uint cabinetSize, ushort fileCount, uint folderOffset, ushort frameCount) {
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
        writer.Write((ushort)1); // tcompTYPE_MSZIP
    }

    private sealed record Member(ArchiveWriteEntry Source, byte[] Name, ushort Date, ushort Time, ushort Attributes);

    private sealed class MsZipFolder : IDisposable {
        private readonly ArchiveSpillStream _encoded = new();
        private readonly MemoryStream _payload = new(FrameSize + 32);
        private readonly ArchiveDeflateEncoder _deflater;
        private readonly byte[] _plain = new byte[FrameSize];
        private readonly byte[] _frameHeader = new byte[8];
        private int _pending;

        internal MsZipFolder(ArchiveCompressionLevel level) => _deflater = new ArchiveDeflateEncoder(_payload, level);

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

        private void WriteFrame() {
            _payload.SetLength(0);
            _payload.WriteByte(0x43);
            _payload.WriteByte(0x4B);
            if (FrameCount != 0) _deflater.Restart();
            _deflater.Write(_plain, 0, _pending);
            _deflater.Finish();

            // MSZIP permits a stored Deflate block. Use it when the encoder's block splits cost more.
            if (_payload.Length > _pending + 7) {
                _payload.SetLength(2);
                _payload.WriteByte(1); // final, uncompressed RFC 1951 block
                WriteStoredLength(_payload, (ushort)_pending);
                WriteStoredLength(_payload, unchecked((ushort)~_pending));
                _payload.Write(_plain, 0, _pending);
            }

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
