namespace OfficeIMO.Archives;

/// <summary>Primary ISO 9660 identifier limits used when building an image.</summary>
public enum Iso9660InterchangeLevel {
    /// <summary>Eight-character directory and file names and three-character file extensions.</summary>
    Level1,
    /// <summary>Directory identifiers of up to 31 characters and file name plus extension of up to 30 characters.</summary>
    Level2
}

/// <summary>Controls the filename views and reproducible metadata of an ISO 9660 image.</summary>
[PowerForge.Fluent.Fluent]
public sealed class Iso9660ArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>The primary filename limits. Defaults to Level 1.</summary>
    public Iso9660InterchangeLevel Level { get; set; }
    /// <summary>Writes a Joliet UCS-2 supplementary hierarchy. Defaults to true.</summary>
    public bool Joliet { get; set; } = true;
    /// <summary>Writes a Rock Ridge hierarchy with UTF-8 filenames and POSIX metadata. Defaults to true.</summary>
    public bool RockRidge { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public new Iso9660ArchiveWriterOptions Clone() => (Iso9660ArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new Iso9660ArchiveWriterOptions {
        Level = Level,
        Joliet = Joliet,
        RockRidge = RockRidge
    });
}

/// <summary>Writes deterministic, single-volume ISO 9660 images of regular files and directories.</summary>
internal sealed class Iso9660ArchiveWriter : BufferedArchiveWriter {
    private readonly Iso9660ArchiveWriterOptions _options;

    /// <summary>Starts an image at the destination's current position. File content is staged as it is added.</summary>
    public Iso9660ArchiveWriter(Stream destination, Iso9660ArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.Iso9660, options, destination, leaveOpen) {
        _options = options ?? new Iso9660ArchiveWriterOptions();
    }

    private protected override void CheckSizes(long length, long total) => Iso9660ImageWriter.CheckFileSize(length);

    private protected override void WriteEntries(Stream destination, IReadOnlyList<ArchiveWriteEntry> entries, CancellationToken token) =>
        StoredArchiveWriter.Create(destination, staged => Iso9660ImageWriter.Write(staged, entries, _options, token), token);
}
