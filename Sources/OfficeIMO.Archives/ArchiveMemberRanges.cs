namespace OfficeIMO.Archives;

/// <summary>Hands out the stored bytes of the members of one read. Members that a private snapshot or staging already holds
/// in memory stay where they are; small neighbours in a temporary file are read together and share one block.</summary>
internal sealed class ArchiveMemberRanges {
    private const int BlockBytes = 1024 * 1024;
    private const int LargestBlockMember = BlockBytes / 4;
    private readonly Stream _source;
    private byte[] _block = Array.Empty<byte>();
    private long _blockOffset;

    private ArchiveMemberRanges(Stream source) => _source = source;

    /// <summary>Returns the ranges of a source whose content never changes, or null when members need arrays of their own.
    /// A member keeps the whole buffer it is in alive, so the selection has to make up at least half of the source.</summary>
    internal static ArchiveMemberRanges? For(Stream source, long selected) {
        if (source is ArchiveSpillStream staged) source = staged.Content;
        long held = source switch {
            MemoryStream memory => memory.TryGetBuffer(out ArraySegment<byte> buffer) ? buffer.Array!.Length : 0,
            ArchivePagedMemory or FileStream => source.Length,
            _ => 0
        };
        return selected > 0 && held > 0 && selected >= held / 2 ? new ArchiveMemberRanges(source) : null;
    }

    /// <summary>Returns a range of the source. False means that the caller has to read it.</summary>
    internal bool TryGet(long offset, long count, CancellationToken token, out ArraySegment<byte> bytes) {
        bytes = default;
        if (offset < 0 || count < 0 || offset > _source.Length - count) return false;
        if (_source is ArchivePagedMemory paged) return paged.TryGetRange(offset, count, out bytes);
        if (_source is MemoryStream memory) {
            if (!memory.TryGetBuffer(out ArraySegment<byte> buffer)) return false;
            bytes = new ArraySegment<byte>(buffer.Array!, buffer.Offset + (int)offset, (int)count);
            return true;
        }
        // Blocks only move forward. Reading a member before them would keep a whole block alive for it.
        if (count > LargestBlockMember || offset < _blockOffset) return false;
        if (offset + count > _blockOffset + _block.Length) {
            byte[] block = ArchiveBuffers.Allocate((int)Math.Min(BlockBytes, _source.Length - offset));
            _source.Position = offset;
            for (int filled = 0; filled < block.Length;) {
                token.ThrowIfCancellationRequested();
                int read = _source.Read(block, filled, block.Length - filled);
                if (read <= 0) return false;
                filled += read;
            }
            _block = block;
            _blockOffset = offset;
        }
        bytes = new ArraySegment<byte>(_block, (int)(offset - _blockOffset), (int)count);
        return true;
    }
}
