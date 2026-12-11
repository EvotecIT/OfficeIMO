namespace OfficeIMO.Archives;

/// <summary>What extraction does with selected symbolic and hard link members.</summary>
public enum ArchiveExtractionLinks {
    /// <summary>A selected link member fails the extraction before anything is published. The default.</summary>
    Refuse,
    /// <summary>Selected link members are left out of the result.</summary>
    Skip,
    /// <summary>Creates links that stay inside the destination. A symbolic link needs a relative target that resolves,
    /// without passing through another link, to a path inside the destination folder. A hard link needs a target that
    /// is a regular file extracted by the same call. Any other link fails the extraction before anything is published.</summary>
    Create
}

/// <summary>Which archived Unix permission bits extraction applies to regular files on supported .NET Unix hosts.</summary>
public enum ArchiveExtractionPermissions {
    /// <summary>Files keep the filesystem defaults. The default.</summary>
    None,
    /// <summary>Applies the three execute bits; other bits keep the filesystem defaults.</summary>
    Execute,
    /// <summary>Applies the read, write and execute bits for owner, group and others. Setuid, setgid and sticky bits are
    /// never applied.</summary>
    All
}
