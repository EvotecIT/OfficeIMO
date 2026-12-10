namespace OfficeIMO.Archives;

/// <summary>What extraction does when the destination folder already holds files.</summary>
public enum ArchiveExtractionOverwrite {
    /// <summary>The destination must be absent or empty; the whole result is published in one directory move. The default.</summary>
    Fail,
    /// <summary>Merges into the destination and keeps existing files.</summary>
    Skip,
    /// <summary>Merges into the destination and replaces existing files.</summary>
    Overwrite,
    /// <summary>Merges into the destination and replaces an existing file only when the archived file is newer. A
    /// member without a stored time counts as newer.</summary>
    OverwriteIfNewer
}
