namespace OfficeIMO.Email.Store;

/// <summary>Allocation state of a PST working file at a point the writer can return to.</summary>
internal readonly struct PstWriterRollbackPoint {
    internal PstWriterRollbackPoint(long streamLength, long nextOffset, long nextAmapOffset, long nextPmapOffset,
        long nextFmapOffset, long nextFpmapOffset, ulong nextBlockBid, ulong nextPageBid, long blockCount,
        uint[] maximumSubnodeNidIndexes) {
        StreamLength = streamLength;
        NextOffset = nextOffset;
        NextAmapOffset = nextAmapOffset;
        NextPmapOffset = nextPmapOffset;
        NextFmapOffset = nextFmapOffset;
        NextFpmapOffset = nextFpmapOffset;
        NextBlockBid = nextBlockBid;
        NextPageBid = nextPageBid;
        BlockCount = blockCount;
        MaximumSubnodeNidIndexes = maximumSubnodeNidIndexes;
    }

    internal long StreamLength { get; }
    internal long NextOffset { get; }
    internal long NextAmapOffset { get; }
    internal long NextPmapOffset { get; }
    internal long NextFmapOffset { get; }
    internal long NextFpmapOffset { get; }
    internal ulong NextBlockBid { get; }
    internal ulong NextPageBid { get; }
    internal long BlockCount { get; }
    internal uint[] MaximumSubnodeNidIndexes { get; }
}
