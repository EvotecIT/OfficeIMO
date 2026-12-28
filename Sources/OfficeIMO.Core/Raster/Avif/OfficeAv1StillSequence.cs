namespace OfficeIMO.Drawing;

/// <summary>Validated single-picture sequence parameters retained separately from pixel reconstruction.</summary>
internal sealed class OfficeAv1StillSequence {
    internal bool ReducedStillHeader { get; set; } = true;
    internal int ForceScreenContentTools { get; set; } = 2;
    internal int ForceIntegerMv { get; set; } = 2;
    internal int OrderHintBits { get; set; }
    internal int FrameIdBits { get; set; }
    /// <summary>0 Main, 1 High (4:4:4) or 2 Professional (4:2:2 and twelve-bit).</summary>
    internal int Profile { get; set; }
    internal int BitDepth { get; set; } = 8;
    internal int SubsamplingX { get; set; } = 1;
    internal int SubsamplingY { get; set; } = 1;
    internal int MaximumWidth { get; set; }
    internal int MaximumHeight { get; set; }
    internal int WidthBits { get; set; }
    internal int HeightBits { get; set; }
    internal int Level { get; set; }
    internal bool Use128Superblock { get; set; }
    internal bool FilterIntra { get; set; }
    internal bool IntraEdgeFilter { get; set; }
    internal bool SuperResolution { get; set; }
    internal bool Cdef { get; set; }
    internal bool Restoration { get; set; }
    internal bool Monochrome { get; set; }
    internal bool SeparateUvDeltaQ { get; set; }
    internal bool FilmGrain { get; set; }
    internal int ChromaSamplePosition { get; set; }
    internal OfficeAvifColorDescription Color { get; set; } = null!;
    internal int FrameOffset { get; set; }
    internal int FrameLength { get; set; }
    /// <summary>Tile groups stored apart from a frame header; null when one frame OBU holds both.</summary>
    internal List<(int Offset, int Length)>? TileGroups { get; set; }
}
