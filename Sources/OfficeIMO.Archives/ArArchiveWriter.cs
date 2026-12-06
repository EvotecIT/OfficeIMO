using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Metadata settings for writing an ordinary ar archive.</summary>
public sealed class ArArchiveWriterOptions : ArchiveWriterOptions {
}

/// <summary>Writes deterministic ordinary ar archives with one flat set of files. Long names use BSD inline name records.</summary>
/// <remarks>Output contains no linker index. The bytes of each file are stored without compression or checksums.</remarks>
public sealed class ArArchiveWriter : ArchiveWriter {
    private const long MaximumMemberBytes = 9_999_999_999L;
    private static readonly byte[] Signature = Encoding.ASCII.GetBytes("!<arch>\n");

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="Finish"/> or Dispose; file content is copied when it is added.</summary>
    public ArArchiveWriter(Stream destination, ArArchiveWriterOptions? options = null, bool leaveOpen = false) {
        ArArchiveWriterOptions settings = options ?? new ArArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) => Create(output, entries, settings));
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

    /// <summary>Archives a folder's files in ordinal path order. Only files are recorded.</summary>
    public static void CreateFromDirectory(string sourceDirectory, Stream destination, ArArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArArchiveWriterOptions();
        Create(destination, ArchiveWriteSource.FromDirectory(sourceDirectory, options, cancellationToken).Where(entry => !entry.IsDirectory).ToList(), options, cancellationToken);
    }

    /// <summary>Atomically archives a folder into a new file. An existing destination causes an I/O error.</summary>
    public static void CreateFromDirectory(string sourceDirectory, string destinationPath, ArArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArArchiveWriterOptions();
        Create(destinationPath, ArchiveWriteSource.FromDirectory(sourceDirectory, options, cancellationToken).Where(entry => !entry.IsDirectory).ToList(), options, cancellationToken);
    }

    /// <summary>Writes to the current position of a writable stream and leaves it open. The stream need not seek.
    /// Member preparation finishes before the first destination write. An output I/O failure can leave a partial result.</summary>
    public static void Create(Stream destination, IEnumerable<ArchiveWriteEntry> entries,
        ArArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destination, output => Write(output, entries, options, cancellationToken), cancellationToken);

    /// <summary>Atomically writes a new ar archive. An existing file is not overwritten.</summary>
    public static void Create(string destinationPath, IEnumerable<ArchiveWriteEntry> entries,
        ArArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destinationPath, output => Write(output, entries, options, cancellationToken), cancellationToken);

    private static void Write(Stream output, IEnumerable<ArchiveWriteEntry> entries, ArArchiveWriterOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        options ??= new ArArchiveWriterOptions();
        var paths = options.CreatePaths();
        var buffer = new byte[65536];
        output.Write(Signature, 0, Signature.Length);
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            if (entry.IsDirectory) throw new NotSupportedException("Ar creation accepts regular files only.");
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
            string mode = Convert.ToString(0x8000 | 0x1a4 | entry.UnixExecuteBits, 8);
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
