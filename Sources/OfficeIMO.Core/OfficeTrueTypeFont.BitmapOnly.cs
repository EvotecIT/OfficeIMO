namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont {
    /// <summary>
    /// Adds empty outlines to a font whose only glyphs are pictures (CBDT and CBLC without glyf), such as the bitmap
    /// release of Noto Color Emoji. Its metrics, characters and pictures then read like those of any other TrueType
    /// font, and a PDF can embed it for its text. Every other font is returned as it is.
    /// </summary>
    internal static byte[] AddOutlinesToBitmapOnlyFont(byte[] data) {
        if (data.Length < 12) return data;
        uint scaler = ReadUInt32(data, 0);
        int count = ReadUInt16(data, 4);
        if (scaler != 0x00010000 && scaler != 0x74727565 || count > MaxFontTableRecords || data.Length < 12 + count * 16) return data;
        var records = new Dictionary<string, (uint Offset, uint Length)>(StringComparer.Ordinal);
        long total = 0;
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            string tag = OfficeOpenTypeTags.ToTag(ReadUInt32(data, record));
            uint offset = ReadUInt32(data, record + 8), length = ReadUInt32(data, record + 12);
            if (records.ContainsKey(tag) || offset > (uint)data.Length || length > (uint)data.Length - offset) return data;
            // Tables that share bytes would make the rebuilt font larger than the file.
            total += length;
            if (total > data.Length) return data;
            records.Add(tag, (offset, length));
        }
        if (records.ContainsKey("glyf") || records.ContainsKey("CFF ") || records.ContainsKey("CFF2")
            || !records.ContainsKey("CBDT") || !records.ContainsKey("CBLC")
            || !records.TryGetValue("maxp", out var profile) || profile.Length < 6
            || !records.TryGetValue("head", out var header) || header.Length < 54) return data;
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, (uint Offset, uint Length)> record in records) {
            var table = new byte[record.Value.Length];
            Buffer.BlockCopy(data, (int)record.Value.Offset, table, 0, table.Length);
            tables.Add(record.Key, table);
        }
        // Equal locations mean that a glyph has no outline. Short locations are enough for that.
        tables["loca"] = new byte[(ReadUInt16(tables["maxp"], 4) + 1) * 2];
        tables["glyf"] = new byte[4];
        PutUInt16(tables["head"], 50, 0);
        return WriteFontFile(tables);
    }
}
