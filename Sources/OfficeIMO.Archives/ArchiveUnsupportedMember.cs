namespace OfficeIMO.Archives;

/// <summary>What extraction does with selected members the destination cannot hold as authored: a path that another member
/// already uses, a name the platform does not allow, or a device, FIFO or socket record.</summary>
/// <remarks><see cref="Skip"/> and <see cref="Rename"/> follow the rules of the platform that extracts. On Windows, reserved
/// device names, <c>&lt; &gt; : " | ? *</c>, control characters and trailing dots and spaces are not allowed. Elsewhere only
/// segments longer than 255 UTF-8 bytes are. Windows and macOS compare paths without case or Unicode normalization; other
/// platforms compare them exactly. Absolute paths and paths with <c>.</c> or <c>..</c> segments always fail the
/// extraction.</remarks>
public enum ArchiveUnsupportedMember {
    /// <summary>Such a member fails the extraction before anything is published, under rules that are portable to every
    /// platform. The default.</summary>
    Fail,
    /// <summary>The member is left out and reported. The first member to use a path keeps it.</summary>
    Skip,
    /// <summary>The member is extracted under a changed name and reported: <c>aux.c</c> becomes <c>aux_.c</c>, <c>a:b</c>
    /// becomes <c>a_b</c>, and the second <c>readme.txt</c> becomes <c>readme (2).txt</c>. Device, FIFO and socket records are
    /// left out.</summary>
    Rename
}

/// <summary>A member that <see cref="ArchiveExtractionOptions.UnsupportedMembers"/> left out or extracted under another path.</summary>
public sealed class ArchiveExtractionAdjustment {
    internal ArchiveExtractionAdjustment(string name, ArchiveEntryKind kind, string? relativePath, string reason) {
        Name = name; Kind = kind; RelativePath = relativePath; Reason = reason;
    }
    /// <summary>The path authored in the archive.</summary>
    public string Name { get; }
    /// <summary>The kind of member.</summary>
    public ArchiveEntryKind Kind { get; }
    /// <summary>The path the member was extracted to, or null when it was left out.</summary>
    public string? RelativePath { get; }
    /// <summary>Why the authored path was not used.</summary>
    public string Reason { get; }
}
