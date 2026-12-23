namespace OfficeIMO.Archives;

/// <summary>A verified member held in memory. A caller that owns the stream alone can take the bytes over instead of
/// copying them; everyone else sees only a read-only stream.</summary>
internal sealed class ArchiveMemberContent : MemoryStream {
    internal ArchiveMemberContent(byte[] bytes) : this(new ArraySegment<byte>(bytes)) { }

    /// <summary>A member whose bytes are part of a larger buffer that never changes.</summary>
    internal ArchiveMemberContent(ArraySegment<byte> bytes) : base(bytes.Array!, bytes.Offset, bytes.Count, writable: false) => Bytes = bytes;

    internal ReadOnlyMemory<byte> Bytes { get; }
}
