namespace OfficeIMO.Archives;

/// <summary>Complete selected members from one atomic grouped read. Dispose closes its streams and releases its member collection.</summary>
public sealed class ArchiveReadBatch : IDisposable {
    private readonly List<ArchiveReadMember> _members;
    private IDisposable? _storage;
    internal ArchiveReadBatch(List<ArchiveReadMember> members, long selectedBytes, long decodedBytes, long workBytes,
        IDisposable? storage = null) {
        _members = members; Members = members.AsReadOnly();
        _storage = storage;
        SelectedBytes = selectedBytes; DecodedBytes = decodedBytes; DecompressionWorkBytes = workBytes;
    }
    /// <summary>Complete members in the requested ordinal order. Empty after disposal.</summary>
    public IReadOnlyList<ArchiveReadMember> Members { get; }
    /// <summary>Complete selected payload bytes retained by this batch, without coalescing duplicate names or aliases.</summary>
    public long SelectedBytes { get; }
    /// <summary>Bytes decoded for the read, including complete selected folders, folder gaps and required RAR5 predecessors.</summary>
    public long DecodedBytes { get; }
    /// <summary>CAB frame or ZIP processing work charged by this read, using the inspection's bounded work units rather than exact CPU time.</summary>
    public long DecompressionWorkBytes { get; }
    /// <summary>Closes every member stream. Inspection disposal does not close these streams; this batch owns their lifetime.</summary>
    public void Dispose() {
        foreach (ArchiveReadMember member in _members) member.Content.Dispose();
        _members.Clear();
        _storage?.Dispose();
        _storage = null;
    }
}

/// <summary>One selected authored record with its complete read-only content. Its containing batch owns the stream.</summary>
public sealed class ArchiveReadMember {
    internal ArchiveReadMember(ArchiveInspectionEntry entry, Stream content) { Entry = entry; Content = content; }
    /// <summary>The original immutable inventory record, retaining raw identity and source ordinal.</summary>
    public ArchiveInspectionEntry Entry { get; }
    /// <summary>Complete length-validated member bytes, initially positioned at zero. Independently usable after inspection disposal.</summary>
    public Stream Content { get; }
}
