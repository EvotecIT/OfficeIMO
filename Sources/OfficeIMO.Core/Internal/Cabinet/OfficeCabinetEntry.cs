namespace OfficeIMO.Core.Internal.Cabinet;

/// <summary>A bounded, decoded Cabinet member. Path safety belongs to the extracting consumer.</summary>
internal sealed class OfficeCabinetEntry {
    internal OfficeCabinetEntry(string name, byte[] data, uint timestamp) {
        Name = name;
        Data = data;
        Timestamp = timestamp;
    }

    internal string Name { get; }
    internal byte[] Data { get; }
    /// <summary>The DOS modification date in the low word and time in the high word.</summary>
    internal uint Timestamp { get; }
}
