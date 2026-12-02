namespace OfficeIMO.Archives {
    /// <summary>Detached declared cost of one grouped member read. Planning neither verifies content nor reserves budgets.</summary>
    public sealed class ArchiveReadPlan {
        internal ArchiveReadPlan(ArchiveInspectionEntry[] entries, long selected, long decoded, long compressed,
            long work, int folders, long frames, int solidFolders = 0) {
            Entries = System.Array.AsReadOnly(entries); SelectedBytes = selected; DecodedBytes = decoded;
            CompressedPayloadBytes = compressed; DecompressionWorkBytes = work;
            CabinetFolderCount = folders; CabinetFrameCount = frames; SevenZipFolderCount = solidFolders;
        }
        /// <summary>Selected immutable inventory records in request order, retaining aliases and duplicate raw names.</summary>
        public IReadOnlyList<ArchiveInspectionEntry> Entries { get; }
        /// <summary>Complete member bytes retained by the grouped read, without coalescing aliases.</summary>
        public long SelectedBytes { get; }
        /// <summary>Declared decoded bytes, including shared folders and required RAR5 solid predecessors.
        /// This measures processing volume.</summary>
        public long DecodedBytes { get; }
        /// <summary>Declared compressed payload bytes, including required shared folders and RAR5 solid prefixes.
        /// Container headers, input snapshots and checksum passes are outside this count.</summary>
        public long CompressedPayloadBytes { get; }
        /// <summary>Planned work units. For 7z, RAR5, compressed legacy RAR and ZIP bzip2, Zstandard or XZ this is a lower bound
        /// that excludes additional work discovered during decoding. The batch reports the actual charged units.</summary>
        public long DecompressionWorkBytes { get; }
        /// <summary>Distinct selected cabinet/folder pairs, including embedded MSI cabinets; zero for ZIP.</summary>
        public int CabinetFolderCount { get; }
        /// <summary>Distinct selected 7z folders; zero for other formats.</summary>
        public int SevenZipFolderCount { get; }
        /// <summary>CFDATA frames in those complete folders, each counted once; zero for ZIP.</summary>
        public long CabinetFrameCount { get; }
    }
}
