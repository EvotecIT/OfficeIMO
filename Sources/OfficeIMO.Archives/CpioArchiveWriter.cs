using System.Text;

namespace OfficeIMO.Archives;

/// <summary>The ASCII header variant used when creating a cpio archive.</summary>
public enum CpioArchiveFormat {
    /// <summary>SVR4 new ASCII (070701).</summary>
    Newc,
    /// <summary>SVR4 new ASCII with a per-file unsigned byte sum (070702).</summary>
    Crc,
    /// <summary>POSIX portable ASCII with base-eight fields (070707).</summary>
    Odc
}

/// <summary>Metadata and format settings for <see cref="CpioArchiveWriter"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CpioArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>The ASCII header variant. Defaults to newc.</summary>
    public CpioArchiveFormat Format { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public new CpioArchiveWriterOptions Clone() => (CpioArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new CpioArchiveWriterOptions {
        Format = Format
    });

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (Format is not (CpioArchiveFormat.Newc or CpioArchiveFormat.Crc or CpioArchiveFormat.Odc))
            throw new ArgumentOutOfRangeException(nameof(Format), "Cpio archives use the newc, crc or odc header.");
    }
}

/// <summary>Writes deterministic newc, crc or odc cpio archives of portable regular files and directories.</summary>
/// <remarks>Members are stored in input order with fixed numeric UID and GID. There are no links or special files.</remarks>
internal sealed class CpioArchiveWriter : ArchiveWriter {
    private const long MaximumOdcFileSize = 8_589_934_591L;
    private const int MaximumOdcShortField = 262_143;

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Complete"/> or Dispose; file content is copied when it is added.</summary>
    public CpioArchiveWriter(Stream destination, CpioArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.Cpio, options) {
        CpioArchiveWriterOptions settings = options ?? new CpioArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            StoredArchiveWriter.Create(output, staged => Write(staged, entries, settings, CancellationToken.None), CancellationToken.None));
    }

    /// <inheritdoc />
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) {
        // Refused here rather than when the buffered entries are written, so the failing Add names the entry.
        if (entry.Kind == ArchiveEntryKind.HardLink) entry.ThrowIfLink("cpio");
        _buffer.Add(entry, cancellationToken);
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

    private static void Write(Stream output, IEnumerable<ArchiveWriteEntry> entries, CpioArchiveWriterOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        options ??= new CpioArchiveWriterOptions();
        CpioArchiveFormat format = options.Format;
        if (format is not (CpioArchiveFormat.Newc or CpioArchiveFormat.Crc or CpioArchiveFormat.Odc))
            throw new ArgumentOutOfRangeException(nameof(options.Format));
        var paths = options.CreatePaths();
        var buffer = new byte[65536];
        long inode = 0;
        foreach (ArchiveWriteEntry item in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(item);
            if (item.Kind == ArchiveEntryKind.HardLink) item.ThrowIfLink("cpio");
            // A symbolic link is a record whose data is the target text, as cpio tools write it.
            ArchiveWriteEntry entry = item.Kind == ArchiveEntryKind.SymbolicLink
                ? item.WithContent(() => new MemoryStream(Encoding.UTF8.GetBytes(item.LinkTarget!), writable: false)) : item;
            string name = entry.IsDirectory ? paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : paths.Add(entry.Path);
            if (name == "TRAILER!!!") throw new NotSupportedException("The name is reserved for the cpio archive trailer: " + name);
            long time = options.Resolve(entry.LastWriteTime)?.ToUnixTimeSeconds() ?? 0;
            if (time < 0 || time > (format == CpioArchiveFormat.Odc ? MaximumOdcFileSize : uint.MaxValue))
                throw new InvalidDataException("The cpio modification time exceeds its header field.");
            inode++;
            if (inode > (format == CpioArchiveFormat.Odc ? MaximumOdcShortField : uint.MaxValue))
                throw new InvalidDataException("The cpio archive cannot assign another distinct inode number.");
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            if (format == CpioArchiveFormat.Odc && nameBytes.Length >= MaximumOdcShortField)
                throw new InvalidDataException("The cpio member name exceeds its odc header field.");
            if (entry.IsDirectory) {
                WriteRecord(output, format, nameBytes, inode, 0x4000 | entry.Mode, time, 0, 0);
            } else {
                int mode = (entry.Kind == ArchiveEntryKind.SymbolicLink ? 0xA000 : 0x8000) | entry.Mode;
                StoredArchiveWriter.WritePayload(output, entry, format == CpioArchiveFormat.Odc ? MaximumOdcFileSize : uint.MaxValue,
                    format == CpioArchiveFormat.Crc, buffer,
                    (length, checksum) => WriteRecord(output, format, nameBytes, inode, mode, time, length, checksum), token);
                Align(output, format);
            }
        }
        token.ThrowIfCancellationRequested();
        WriteRecord(output, format, Encoding.ASCII.GetBytes("TRAILER!!!"), 0, 0, 0, 0, 0);
    }

    private static void WriteRecord(Stream output, CpioArchiveFormat format, byte[] name, long inode, int mode, long time,
        long length, uint checksum) {
        int nameLength = checked(name.Length + 1);
        string header = format == CpioArchiveFormat.Odc
            ? OdcHeader(inode, mode, time, nameLength, length)
            : NewcHeader(format == CpioArchiveFormat.Crc, inode, mode, time, nameLength, length, checksum);
        byte[] bytes = Encoding.ASCII.GetBytes(header);
        output.Write(bytes, 0, bytes.Length);
        output.Write(name, 0, name.Length);
        output.WriteByte(0);
        Align(output, format);
    }

    // In field order: device, inode, mode, UID, GID, link count, device node, time, name length and file size.
    private static string OdcHeader(long inode, int mode, long time, int nameLength, long length) =>
        "070707000000" + Octal(inode, 6) + Octal(mode, 6) + "000000000000000001000000"
        + Octal(time, 11) + Octal(nameLength, 6) + Octal(length, 11);

    // In field order: inode, mode, UID, GID, link count, time, size, device identities, name length and byte sum.
    private static string NewcHeader(bool crc, long inode, int mode, long time, int nameLength, long length, uint checksum) =>
        (crc ? "070702" : "070701") + Hex(inode) + Hex(mode) + "000000000000000000000001" + Hex(time) + Hex(length)
        + "00000000000000000000000000000000" + Hex(nameLength) + Hex(checksum);

    private static string Octal(long value, int width) => Convert.ToString(value, 8).PadLeft(width, '0');
    private static string Hex(long value) => Convert.ToString(value, 16).PadLeft(8, '0');

    private static void Align(Stream output, CpioArchiveFormat format) {
        if (format == CpioArchiveFormat.Odc) return;
        while ((output.Position & 3) != 0) output.WriteByte(0);
    }
}
