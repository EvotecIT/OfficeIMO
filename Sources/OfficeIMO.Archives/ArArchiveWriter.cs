using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Metadata settings for writing an ordinary ar archive.</summary>
internal sealed class ArArchiveWriterOptions : ArchiveWriterOptions {
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new ArArchiveWriterOptions());
}

/// <summary>Writes deterministic ordinary ar archives with one flat set of files. Long names use BSD inline name records.</summary>
/// <remarks>Output contains no linker index. The bytes of each file are stored without compression or checksums.</remarks>
internal sealed class ArArchiveWriter : ArchiveWriter {
    private const long MaximumMemberBytes = 9_999_999_999L;
    private static readonly byte[] Signature = Encoding.ASCII.GetBytes("!<arch>\n");

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Complete"/> or Dispose; file content is copied when it is added.</summary>
    public ArArchiveWriter(Stream destination, ArArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.Ar, options) {
        ArArchiveWriterOptions settings = options ?? new ArArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            StoredArchiveWriter.Create(output, staged => Write(staged, entries, settings, CancellationToken.None), CancellationToken.None));
    }

    /// <inheritdoc />
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) {
        // Refused here rather than when the buffered entries are written, so the failing Add names the entry.
        if (entry.Kind != ArchiveEntryKind.File) throw new NotSupportedException("Ar creation accepts regular files only.");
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

    private static void Write(Stream output, IEnumerable<ArchiveWriteEntry> entries, ArArchiveWriterOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        options ??= new ArArchiveWriterOptions();
        var paths = options.CreatePaths();
        var buffer = new byte[65536];
        output.Write(Signature, 0, Signature.Length);
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            if (entry.Kind != ArchiveEntryKind.File) throw new NotSupportedException("Ar creation accepts regular files only.");
            string name = paths.Add(entry.Path);
            if (name.IndexOf('/') >= 0) throw new NotSupportedException("Ar creation accepts flat member names only.");
            if (ArArchiveDirectory.IsBsdSymbolIndex(name)) throw new NotSupportedException("The name is reserved for a BSD ar linker index: " + name);
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            bool shortName = name != "#1" && nameBytes.Length <= 15 && nameBytes.All(value => value > 32 && value < 127);
            int nameSize = shortName ? 0 : nameBytes.Length;
            string identifier = shortName ? name + "/" : "#1/" + nameSize.ToString(CultureInfo.InvariantCulture);
            long seconds = options.Resolve(entry.LastWriteTime)?.ToUnixTimeSeconds() ?? 0;
            if (seconds < 0) throw new InvalidDataException("This ar profile requires modification times at or after the Unix epoch.");
            string time = seconds.ToString(CultureInfo.InvariantCulture);
            string mode = Convert.ToString(0x8000 | entry.Mode, 8);
            long storedSize = 0;
            StoredArchiveWriter.WritePayload(output, entry, MaximumMemberBytes - nameSize, false, buffer, (length, _) => {
                storedSize = length + nameSize;
                WriteHeader(output, identifier, time, mode, storedSize);
                if (!shortName) output.Write(nameBytes, 0, nameBytes.Length);
            }, token);
            if ((storedSize & 1) != 0) output.WriteByte((byte)'\n');
        }
        token.ThrowIfCancellationRequested();
    }

    private static void WriteHeader(Stream output, string identifier, string time, string mode, long size) {
        string header = identifier.PadRight(16) + time.PadRight(12) + "0     0     " + mode.PadRight(8)
            + size.ToString(CultureInfo.InvariantCulture).PadRight(10) + (char)96 + "\n";
        byte[] bytes = Encoding.ASCII.GetBytes(header);
        output.Write(bytes, 0, bytes.Length);
    }
}
