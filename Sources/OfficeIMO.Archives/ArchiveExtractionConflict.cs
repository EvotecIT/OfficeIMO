namespace OfficeIMO.Archives;

/// <summary>What extraction does when the destination folder already holds files.</summary>
/// <remarks>A save writes one file, so <see cref="OfficeFileConflictPolicy"/> decides about that file alone. Extraction writes
/// a folder, so these values decide between publishing the whole folder at once and merging file by file into an existing
/// one; <see cref="Skip"/> and <see cref="OverwriteIfNewer"/> have no save counterpart, and there is no
/// <see cref="OfficeFileConflictPolicy.Rename"/>.</remarks>
public enum ArchiveExtractionConflict {
    /// <summary>The destination must be absent or empty; the whole result is published in one directory move. The default.</summary>
    Fail,
    /// <summary>Merges into the destination and keeps existing files.</summary>
    Skip,
    /// <summary>Merges into the destination and replaces existing files.</summary>
    Overwrite,
    /// <summary>Merges into the destination and replaces an existing file only when the archived file is newer. A
    /// member without a stored time never replaces a file, and one that stores only a local time, as CAB, legacy RAR and
    /// many ZIP members do, has to be newer by more than that time's two-second precision.
    /// A local time is read in this computer's time zone, because the archive does not record the one it was written in.</summary>
    OverwriteIfNewer
}
