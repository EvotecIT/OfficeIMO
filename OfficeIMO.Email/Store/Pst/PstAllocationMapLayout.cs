namespace OfficeIMO.Email.Store;

/// <summary>Periodic allocation-map placement for the 512-byte Unicode PST format.</summary>
internal static class PstAllocationMapLayout {
    private const int PageSize = 512;
    private const int MapDataLength = 496;

    internal const long FirstAmapOffset = 0x4400;
    internal const long FirstPmapOffset = FirstAmapOffset + PageSize;
    internal const long AmapInterval = MapDataLength * 8L * 64;
    internal const long PmapInterval = AmapInterval * 8;

    // The header holds 128 FMap bytes for 128 AMaps and 128 FPMap bytes for 1024 PMaps.
    internal const long FirstFmapOffset = FirstAmapOffset + 128 * AmapInterval + 2 * PageSize;
    internal const long FmapInterval = MapDataLength * AmapInterval;
    // Outlook Inbox Repair Tool expects the FPMap immediately after the PMap.
    internal const long FirstFpmapOffset = FirstAmapOffset + 128 * 64 * AmapInterval + 2 * PageSize;
    internal const long FpmapInterval = MapDataLength * 64 * AmapInterval;
}
