namespace OfficeIMO.Archives;

/// <summary>One verified member read into memory. Its content is owned by the caller and independent of the inspection.</summary>
public sealed class ArchiveEntryData {
    internal ArchiveEntryData(ArchiveEntry entry, ReadOnlyMemory<byte> data) { Entry = entry; Bytes = data; }
    /// <summary>The inventory entry the content belongs to.</summary>
    public ArchiveEntry Entry { get; }
    /// <summary>Complete decoded bytes, validated against the declared length and available member checksums.</summary>
    public ReadOnlyMemory<byte> Bytes { get; }
}
