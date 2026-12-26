namespace OfficeIMO.Archives;

/// <summary>One member met while enumerating an archive forward with <see cref="ArchiveReader.Enumerate"/>.</summary>
public sealed class ArchiveStreamEntry {
    private readonly Func<CancellationToken, Stream> _open;
    private readonly Func<bool>? _confirmed;
    private bool _current = true;

    internal ArchiveStreamEntry(ArchiveEntry entry, Func<CancellationToken, Stream> open, Func<bool>? confirmed = null) {
        Entry = entry; _open = open; _confirmed = confirmed;
    }

    /// <summary>The member's metadata.</summary>
    public ArchiveEntry Entry { get; }

    /// <summary>Whether this member comes from a ZIP read with <see cref="ArchiveReaderOptions.ReadZipForward"/> whose directory hasn't
    /// been checked yet. The directory is at the end of a ZIP and decides which members the archive has, so until then another
    /// program may see a different member here, or none. It becomes false for every member once the enumeration has reached
    /// the end without an exception. It is always false for other formats and for a ZIP that was stored first.</summary>
    public bool IsProvisional => _confirmed?.Invoke() == false;

    /// <summary>Opens the member's content. Only regular files have content. The stream is valid until the enumeration
    /// moves to the next member; read it before then.</summary>
    /// <exception cref="InvalidOperationException">The enumeration has already moved past this member.</exception>
    /// <exception cref="NotSupportedException">The member is not a regular file, or its content cannot be read.</exception>
    public Stream OpenRead(CancellationToken cancellationToken = default) {
        if (!_current) throw new InvalidOperationException("The enumeration has moved past this archive member.");
        if (Entry.Kind != ArchiveEntryKind.File)
            throw new NotSupportedException("Only regular archive files have readable content.");
        return _open(cancellationToken);
    }

    internal void Retire() => _current = false;
}
