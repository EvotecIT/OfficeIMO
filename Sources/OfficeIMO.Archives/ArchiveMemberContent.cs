namespace OfficeIMO.Archives;

/// <summary>A verified member held in one array. A caller that owns the stream alone can take the array over instead of
/// copying it; everyone else sees only a read-only stream.</summary>
internal sealed class ArchiveMemberContent : MemoryStream {
    internal ArchiveMemberContent(byte[] bytes) : base(bytes, writable: false) => Bytes = bytes;

    internal byte[] Bytes { get; }
}
