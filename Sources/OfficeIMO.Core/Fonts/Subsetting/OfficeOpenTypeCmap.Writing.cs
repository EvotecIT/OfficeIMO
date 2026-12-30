namespace OfficeIMO.Drawing;

internal static partial class OfficeOpenTypeCmap {
    internal static byte[] BuildUnicodeCmap(SortedList<int, int> mappings,
        SortedDictionary<(int Selector, int Scalar), int>? variationSequences = null) {
        var basic = mappings.Where(static mapping => mapping.Key < 0xFFFF).ToList();
        // Reserve U+FFFF for format 4's sentinel; format 12 carries an explicit mapping.
        // Keep synthesized format 4 tables compact; larger mappings use format 12.
        byte[]? format4 = basic.Count < MaximumSubtables * 16 ? BuildFormat4(basic) : null;
        bool needsFull = format4 == null || basic.Count != mappings.Count;
        var subtables = new List<(ushort Platform, ushort Encoding, byte[] Data)>();
        if (variationSequences is { Count: > 0 }) subtables.Add((0, 5, BuildFormat14(variationSequences)));
        if (format4 != null) subtables.Add((3, 1, format4));
        if (needsFull) subtables.Add((3, 10, BuildFormat12(mappings)));
        using var output = new MemoryStream();
        WriteUInt16(output, 0);
        WriteUInt16(output, (ushort)subtables.Count);
        int offset = 4 + subtables.Count * 8;
        foreach ((ushort platform, ushort encoding, byte[] data) in subtables) {
            WriteUInt16(output, platform);
            WriteUInt16(output, encoding);
            WriteUInt32(output, (uint)offset);
            offset += data.Length;
        }
        foreach ((_, _, byte[] data) in subtables) output.Write(data, 0, data.Length);
        return output.ToArray();
    }

    // Every sequence names its glyph, also one whose glyph the character has on its own.
    private static byte[] BuildFormat14(SortedDictionary<(int Selector, int Scalar), int> sequences) {
        var selectors = sequences.GroupBy(static sequence => sequence.Key.Selector).ToList();
        using var output = new MemoryStream();
        int offset = 10 + selectors.Count * 11;
        WriteUInt16(output, 14);
        WriteUInt32(output, (uint)(offset + selectors.Count * 4 + sequences.Count * 5));
        WriteUInt32(output, (uint)selectors.Count);
        foreach (var selector in selectors) {
            WriteUInt24(output, selector.Key);
            WriteUInt32(output, 0);
            WriteUInt32(output, (uint)offset);
            offset += 4 + selector.Count() * 5;
        }
        foreach (var selector in selectors) {
            WriteUInt32(output, (uint)selector.Count());
            foreach (var sequence in selector) {
                WriteUInt24(output, sequence.Key.Scalar);
                WriteUInt16(output, (ushort)sequence.Value);
            }
        }
        return output.ToArray();
    }

    // One segment per mapped character keeps the table simple; simple fonts map at most 256 codes.
    internal static byte[] BuildFormat4(List<KeyValuePair<int, int>> mappings) {
        int segments = mappings.Count + 1;
        int searchRange = 2;
        int entrySelector = 0;
        while (searchRange * 2 <= segments * 2) {
            searchRange *= 2;
            entrySelector++;
        }
        using var output = new MemoryStream();
        WriteUInt16(output, 4);
        WriteUInt16(output, (ushort)(16 + segments * 8));
        WriteUInt16(output, 0);
        WriteUInt16(output, (ushort)(segments * 2));
        WriteUInt16(output, (ushort)searchRange);
        WriteUInt16(output, (ushort)entrySelector);
        WriteUInt16(output, (ushort)(segments * 2 - searchRange));
        foreach (var mapping in mappings) WriteUInt16(output, (ushort)mapping.Key);
        WriteUInt16(output, 0xFFFF);
        WriteUInt16(output, 0);
        foreach (var mapping in mappings) WriteUInt16(output, (ushort)mapping.Key);
        WriteUInt16(output, 0xFFFF);
        foreach (var mapping in mappings) WriteUInt16(output, unchecked((ushort)(mapping.Value - mapping.Key)));
        WriteUInt16(output, 1);
        for (int segment = 0; segment < segments; segment++) WriteUInt16(output, 0);
        return output.ToArray();
    }

    private static byte[] BuildFormat12(SortedList<int, int> mappings) {
        var groups = new List<(int Start, int End, int Glyph)>();
        foreach (var mapping in mappings) {
            if (groups.Count > 0) {
                var previous = groups[groups.Count - 1];
                if (mapping.Key == previous.End + 1 && mapping.Value == previous.Glyph + mapping.Key - previous.Start) {
                    groups[groups.Count - 1] = (previous.Start, mapping.Key, previous.Glyph);
                    continue;
                }
            }
            groups.Add((mapping.Key, mapping.Key, mapping.Value));
        }
        if (groups.Count > MaximumFormat12Groups)
            throw new InvalidOperationException("The synthesized cmap exceeds the format-12 group budget.");
        using var output = new MemoryStream(16 + groups.Count * 12);
        WriteUInt16(output, 12);
        WriteUInt16(output, 0);
        WriteUInt32(output, (uint)(16 + groups.Count * 12));
        WriteUInt32(output, 0);
        WriteUInt32(output, (uint)groups.Count);
        foreach (var group in groups) {
            WriteUInt32(output, (uint)group.Start);
            WriteUInt32(output, (uint)group.End);
            WriteUInt32(output, (uint)group.Glyph);
        }
        return output.ToArray();
    }

    private static void WriteUInt16(MemoryStream output, ushort value) {
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)value);
    }

    private static void WriteUInt24(MemoryStream output, int value) {
        output.WriteByte((byte)(value >> 16));
        WriteUInt16(output, (ushort)value);
    }

    private static void WriteUInt32(MemoryStream output, uint value) {
        WriteUInt16(output, (ushort)(value >> 16));
        WriteUInt16(output, (ushort)value);
    }
}
