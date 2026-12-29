using System.Text;

namespace OfficeIMO.Drawing.Binary;

/// <summary>Builds the property table (FOPT) of an OfficeArt shape.</summary>
internal sealed class OfficeArtPropertyTableWriter {
    private const ushort PropertyMask = 0x3FFF, BlipId = 0x4000, Complex = 0x8000;
    private readonly List<(ushort Id, uint Value, byte[]? Data)> _properties = new();

    internal int Count => _properties.Count;

    /// <summary>The properties as they were added: their numbers with the flags for images and data, their values and their data.</summary>
    internal IReadOnlyList<(ushort Id, uint Value, byte[]? Data)> Properties => _properties;

    internal void Add(ushort operationId, uint value, byte[]? data) => _properties.Add((operationId, data == null ? value : checked((uint)data.Length), data));

    internal void Add(ushort propertyId, uint value) => _properties.Add((propertyId, value, null));

    internal void Add(ushort propertyId, int value) => Add(propertyId, unchecked((uint)value));

    /// <summary>Adds a number as a fixed-point value with 16 fractional bits.</summary>
    internal void AddFixedPoint(ushort propertyId, double value) => Add(propertyId,
        (int)Math.Max(int.MinValue, Math.Min(int.MaxValue, Math.Round(value * 65536D, MidpointRounding.AwayFromZero))));

    /// <summary>Adds the number of an image in the image store.</summary>
    internal void AddImage(ushort propertyId, uint storeIndex) => _properties.Add(((ushort)(propertyId | BlipId), storeIndex, null));

    internal void AddData(ushort propertyId, byte[] data) => _properties.Add(((ushort)(propertyId | Complex), checked((uint)data.Length), data));

    internal void AddText(ushort propertyId, string? text) {
        if (!string.IsNullOrEmpty(text)) AddData(propertyId, Encoding.Unicode.GetBytes(text + "\0"));
    }

    /// <summary>The contents of the table: its entries in the order of their numbers, then the data of the complex ones.</summary>
    internal byte[] ToPayload() {
        var ordered = _properties.OrderBy(static property => property.Id & PropertyMask).ToArray();
        var payload = new byte[checked(ordered.Length * 6 + ordered.Sum(static property => property.Data?.Length ?? 0))];
        int entry = 0, data = ordered.Length * 6;
        foreach (var property in ordered) {
            WriteUInt16(payload, entry, property.Id);
            WriteUInt32(payload, entry + 2, property.Value);
            entry += 6;
            if (property.Data == null) continue;
            Buffer.BlockCopy(property.Data, 0, payload, data, property.Data.Length);
            data += property.Data.Length;
        }
        return payload;
    }

    /// <summary>Starts an array property: its element count, stored twice, and the size of an element.</summary>
    internal static byte[] CreateArray(int count, int elementSize) {
        var data = new byte[checked(6 + count * elementSize)];
        WriteUInt16(data, 0, checked((ushort)count));
        WriteUInt16(data, 2, checked((ushort)count));
        WriteUInt16(data, 4, checked((ushort)elementSize));
        return data;
    }

    internal static void WriteUInt16(byte[] data, int offset, ushort value) {
        data[offset] = unchecked((byte)value);
        data[offset + 1] = (byte)(value >> 8);
    }

    internal static void WriteUInt32(byte[] data, int offset, uint value) {
        WriteUInt16(data, offset, unchecked((ushort)value));
        WriteUInt16(data, offset + 2, (ushort)(value >> 16));
    }
}
