namespace OfficeIMO.Archives;

/// <summary>One verified member read into memory by the format-specific readers.</summary>
internal sealed class ArchiveMemberData {
    internal ArchiveMemberData(string relativePath, byte[] data) { RelativePath = relativePath; Data = data; }
    /// <summary>Portable relative member path, preserving case and using forward slashes.</summary>
    internal string RelativePath { get; }
    /// <summary>Complete decoded bytes, validated against the declared length and available member checksums.</summary>
    internal byte[] Data { get; }
    /// <summary>Decoded content length in bytes.</summary>
    internal long Length => Data.LongLength;
}
