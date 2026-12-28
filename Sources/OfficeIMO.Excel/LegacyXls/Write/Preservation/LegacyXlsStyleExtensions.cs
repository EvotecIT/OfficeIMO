using OfficeIMO.Excel.LegacyXls.Biff;
using System.Globalization;

namespace OfficeIMO.Excel.LegacyXls.Write;

/// <summary>
/// The colors of a cell format the palette has no room for. The format takes the closest palette color, which older
/// readers show, and its XFExt record keeps the exact one.
/// </summary>
internal sealed class LegacyXlsExtendedColors {
    private readonly List<(ushort Property, string Argb)> _colors = new();

    /// <summary>The XFExt property of the color being resolved; null for a color that has no such record, as in rich text.</summary>
    internal ushort? Property { get; set; }

    internal int Count => _colors.Count;

    /// <summary>Drops the colors noted after the first <paramref name="count"/>, as for a font that is not used after all.</summary>
    internal void RemoveFrom(int count) => _colors.RemoveRange(count, _colors.Count - count);

    internal bool TryAdd(string argb) {
        if (Property is not ushort property) return false;
        _colors.Add((property, argb));
        return true;
    }

    /// <summary>The XFExt properties of the colors noted since the last call, or null when there are none.</summary>
    internal byte[]? TakeProperties() {
        if (_colors.Count == 0) return null;
        const int size = 20;
        var properties = new byte[2 + _colors.Count * size];
        LegacyXlsStyleExtensions.WriteUInt16(properties, 0, checked((ushort)_colors.Count));
        for (int index = 0; index < _colors.Count; index++) {
            (ushort property, string argb) = _colors[index];
            int offset = 2 + index * size;
            LegacyXlsStyleExtensions.WriteUInt16(properties, offset, property);
            LegacyXlsStyleExtensions.WriteUInt16(properties, offset + 2, size);
            // A full color: the RGB type, no tint, then red, green, blue and alpha.
            LegacyXlsStyleExtensions.WriteUInt16(properties, offset + 4, 2);
            for (int channel = 0; channel < 3; channel++) {
                properties[offset + 8 + channel] = byte.Parse(argb.Substring(2 + channel * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            }
            properties[offset + 11] = 0xff;
        }
        _colors.Clear();
        return properties;
    }
}

/// <summary>Builds the records that extend cell formats, and the checksum that ties them to the XF records.</summary>
internal static class LegacyXlsStyleExtensions {
    internal const ushort ChecksumRecord = 0x087c;
    internal const ushort ExtensionRecord = 0x087d;

    /// <summary>The XF bit, in the 32 bits at offset 14, of a format with an XFExt record.</summary>
    internal const byte ExtendedFormatFlag = 0x02;
    internal const int ExtendedFormatFlagOffset = 17;

    /// <summary>The fewest XFExt records that can follow the checksum, by the XFS rule of the Globals Substream in MS-XLS.</summary>
    internal const int MinimumExtensions = 16;

    private static readonly uint[] ChecksumTable = CreateChecksumTable();

    /// <summary>
    /// Whether the XFExt records of a workbook still describe its formats, so the checksum can be renewed. A program that
    /// doesn't know these records can change the formats and leave the checksum, and Excel then ignores the records. A
    /// checksum that matches the first formats only is that of a workbook to which formats were added at the end.
    /// </summary>
    internal static bool CanExtend(IEnumerable<BiffRecord> records) {
        byte[]? checksum = null;
        bool extended = false;
        var formats = new List<byte[]>();
        foreach (BiffRecord record in records) {
            if (record.Type == 0x00e0) formats.Add(record.Payload);
            else if (record.Type == ChecksumRecord) checksum = record.Payload;
            else if (record.Type == ExtensionRecord) extended = true;
        }
        if (checksum == null) return !extended;
        return checksum.Length >= 20 && BiffRecordReader.ReadUInt16(checksum, 14) <= formats.Count
            && BuildChecksum(formats.Take(BiffRecordReader.ReadUInt16(checksum, 14))).Skip(14).SequenceEqual(checksum.Skip(14).Take(6));
    }

    internal static byte[] BuildExtension(ushort formatIndex, byte[] properties) {
        var payload = new byte[18 + properties.Length];
        WriteUInt16(payload, 0, ExtensionRecord);
        WriteUInt16(payload, 14, formatIndex);
        Buffer.BlockCopy(properties, 0, payload, 18, properties.Length);
        return payload;
    }

    /// <summary>
    /// The number and checksum of the XF records. Excel ignores every XFExt record of a workbook, and so its theme and RGB
    /// colors, when they don't match.
    /// </summary>
    internal static byte[] BuildChecksum(IEnumerable<byte[]> formats) {
        uint checksum = 0;
        int count = 0;
        foreach (byte[] format in formats) {
            foreach (byte value in format) checksum = (checksum << 8) ^ ChecksumTable[(checksum >> 24) ^ value];
            count++;
        }

        var payload = new byte[20];
        WriteUInt16(payload, 0, ChecksumRecord);
        WriteUInt16(payload, 14, checked((ushort)count));
        WriteUInt16(payload, 16, (ushort)checksum);
        WriteUInt16(payload, 18, (ushort)(checksum >> 16));
        return payload;
    }

    internal static void WriteUInt16(byte[] buffer, int offset, ushort value) {
        buffer[offset] = (byte)value;
        buffer[offset + 1] = (byte)(value >> 8);
    }

    // The table of the MsoCrc32Compute checksum in MS-OSHARED, whose entries keep only their low 16 bits.
    private static uint[] CreateChecksumTable() {
        var table = new uint[256];
        for (uint index = 0; index < table.Length; index++) {
            uint value = index << 24;
            for (int bit = 0; bit < 8; bit++) value = (value & 0x80000000U) != 0 ? (value << 1) ^ 0xafU : value << 1;
            table[index] = value & 0xffffU;
        }
        return table;
    }
}
