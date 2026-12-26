namespace OfficeIMO.Provenance;

/// <summary>An embedded C2PA manifest store together with the bytes its carrier occupies in the asset.</summary>
/// <remarks>Recorded for verification only; ordinary inspection does not keep a copy of the store.</remarks>
internal sealed class OfficeC2paStoreLocation {
    private OfficeC2paStoreLocation(byte[] store, int regionOffset, int regionLength) {
        Store = store;
        RegionOffset = regionOffset;
        RegionLength = regionLength;
    }

    /// <summary>The reassembled store, including any bytes that follow it inside the carrier.</summary>
    internal byte[] Store { get; }
    /// <summary>First asset byte of the carrier, including its container header. Unused for ZIP entries.</summary>
    internal int RegionOffset { get; }
    /// <summary>Length of the carrier in the asset, or zero when it has no byte range of its own.</summary>
    internal int RegionLength { get; }

    /// <summary>
    /// An intact TIFF file keeps the store in the last directory, where current versions of the specification put it.
    /// Structural inspection still accepts the first directory only.
    /// </summary>
    internal bool IsInLastTiffDirectory { get; private set; }

    internal OfficeC2paStoreLocation InLastTiffDirectory(bool value) {
        IsInLastTiffDirectory = value;
        return this;
    }

    internal static OfficeC2paStoreLocation? Create(OfficeProvenanceOptions options, byte[]? store, int regionOffset, int regionLength) =>
        options.CaptureC2paStores && store != null ? new OfficeC2paStoreLocation(store, regionOffset, regionLength) : null;

    internal static OfficeC2paStoreLocation? Create(
        OfficeProvenanceOptions options, byte[] data, int storeOffset, int storeLength, int regionOffset, int regionLength) =>
        options.CaptureC2paStores
            ? new OfficeC2paStoreLocation(Copy(data, storeOffset, storeLength), regionOffset, regionLength) : null;

    internal static byte[] Copy(byte[] data, int offset, int length) {
        var copy = new byte[length];
        Buffer.BlockCopy(data, offset, copy, 0, length);
        return copy;
    }
}
