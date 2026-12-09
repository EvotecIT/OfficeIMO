namespace OfficeIMO.Archives;

/// <summary>Primary ISO 9660 identifier limits used when building an image.</summary>
public enum Iso9660InterchangeLevel {
    /// <summary>Eight-character directory and file names and three-character file extensions.</summary>
    Level1,
    /// <summary>Directory identifiers of up to 31 characters and file name plus extension of up to 30 characters.</summary>
    Level2
}

/// <summary>Controls the filename views and reproducible metadata of an ISO 9660 image.</summary>
public sealed class Iso9660ArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>The primary filename limits. Defaults to Level 1.</summary>
    public Iso9660InterchangeLevel Level { get; set; }
    /// <summary>Writes a Joliet UCS-2 supplementary hierarchy. Defaults to true.</summary>
    public bool Joliet { get; set; } = true;
    /// <summary>Writes a Rock Ridge hierarchy with UTF-8 filenames and POSIX metadata. Defaults to true.</summary>
    public bool RockRidge { get; set; } = true;
}

/// <summary>Writes deterministic, single-volume ISO 9660 images of regular files and directories.</summary>
public sealed class Iso9660ArchiveWriter : ArchiveWriter {
    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an image at the destination's current position. File content is staged as it is added.</summary>
    public Iso9660ArchiveWriter(Stream destination, Iso9660ArchiveWriterOptions? options = null, bool leaveOpen = false) {
        var settings = options ?? new Iso9660ArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) => Create(output, entries, settings),
            (length, _) => Iso9660ImageWriter.CheckFileSize(length));
    }

    /// <inheritdoc />
    public override void Add(ArchiveWriteEntry entry, CancellationToken cancellationToken = default) => _buffer.Add(entry, cancellationToken);

    /// <inheritdoc />
    public override void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) =>
        _buffer.Add(ArchiveWriteEntry.File(path, content, lastWriteTime), default);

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

    /// <summary>Archives a directory to a writable stream. The stream stays open and can be nonseekable.</summary>
    public static void CreateFromDirectory(string sourceDirectory, Stream destination, Iso9660ArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new Iso9660ArchiveWriterOptions();
        Create(destination, ArchiveWriteSource.FromDirectory(sourceDirectory, options, cancellationToken), options, cancellationToken);
    }

    /// <summary>Atomically archives a directory to a new image. An existing image causes an I/O error.</summary>
    public static void CreateFromDirectory(string sourceDirectory, string destinationPath, Iso9660ArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new Iso9660ArchiveWriterOptions();
        Create(destinationPath, ArchiveWriteSource.FromDirectory(sourceDirectory, options, cancellationToken), options, cancellationToken);
    }

    /// <summary>Writes an image at the current position. The destination stays open and can be nonseekable.</summary>
    public static void Create(Stream destination, IEnumerable<ArchiveWriteEntry> entries, Iso9660ArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destination, output => Iso9660ImageWriter.Write(output, entries, options, cancellationToken), cancellationToken);

    /// <summary>Atomically creates an image file without overwriting an existing file.</summary>
    public static void Create(string destinationPath, IEnumerable<ArchiveWriteEntry> entries, Iso9660ArchiveWriterOptions? options = null,
        CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destinationPath, output => Iso9660ImageWriter.Write(output, entries, options, cancellationToken), cancellationToken);
}
