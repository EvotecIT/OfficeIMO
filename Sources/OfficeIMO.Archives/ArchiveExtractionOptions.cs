namespace OfficeIMO.Archives;

/// <summary>Limits and settings for extracting an archive to a directory. Every reading limit of
/// <see cref="ArchiveReaderOptions"/> applies, with the same defaults.</summary>
public sealed class ArchiveExtractionOptions : ArchiveReaderOptions {
    /// <summary>Allowed package formats. Null permits every supported format.
    /// A compression wrapper is refused before decoding when neither its single-file nor its TAR format is allowed.
    /// Otherwise the decoded format is checked before publication.</summary>
    public IReadOnlyCollection<ArchiveFormat>? AllowedFormats { get; set; }
    /// <summary>Restores the three archived Unix execute bits on regular files on supported .NET Unix hosts.
    /// Other mode bits retain the filesystem defaults.</summary>
    public bool RestoreUnixExecutePermissions { get; set; }
    /// <summary>Optional file selection predicate receiving a normalized authored relative path.
    /// MSI aliases invoke it once with their deterministic logical target.
    /// All member names remain subject to safety, collision and payload-consistency checks.</summary>
    public Func<string, bool>? IncludeFile { get; set; }
    /// <summary>What to do when the destination already holds files. Defaults to <see cref="ArchiveExtractionOverwrite.Fail"/>.
    /// The merging policies verify and stage the whole archive first, then move each file into place; a file and a folder
    /// with the same path are never replaced by one another.</summary>
    public ArchiveExtractionOverwrite Overwrite { get; set; }
}
