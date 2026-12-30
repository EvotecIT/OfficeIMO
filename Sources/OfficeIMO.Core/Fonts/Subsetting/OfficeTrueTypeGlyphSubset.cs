namespace OfficeIMO.Drawing;

/// <summary>Copies the selected glyphs of a TrueType <c>glyf</c> table. Glyph ids stay the same; other glyphs become empty.</summary>
internal static class OfficeTrueTypeGlyphSubset {
    /// <summary>Reads the glyph offsets, one more than there are glyphs.</summary>
    internal static uint[] ReadLoca(byte[] data, int loca, int glyphCount, bool longFormat) {
        EnsureRange(data, loca, checked((glyphCount + 1) * (longFormat ? 4 : 2)));
        var offsets = new uint[glyphCount + 1];
        for (int index = 0; index < offsets.Length; index++) {
            offsets[index] = longFormat
                ? (uint)ReadUInt16(data, loca + index * 4) << 16 | (uint)ReadUInt16(data, loca + index * 4 + 2)
                : (uint)ReadUInt16(data, loca + index * 2) * 2U;
        }
        return offsets;
    }

    /// <summary>Adds every glyph that the composite glyphs of <paramref name="glyphs"/> are built from.</summary>
    internal static void AddCompositeComponents(byte[] data, int glyf, uint[] offsets, ISet<int> glyphs) {
        var queue = new Queue<int>(glyphs);
        long read = 0;
        while (queue.Count > 0) {
            int glyph = queue.Dequeue();
            if (glyph >= 0 && glyph < offsets.Length - 1 && offsets[glyph + 1] > offsets[glyph]) read += offsets[glyph + 1] - offsets[glyph];
            // Damaged offsets can name the same outlines many times.
            if (read > data.Length) throw new NotSupportedException("The TrueType glyph offsets repeat their data.");
            foreach (int component in ReadComponents(data, glyf, offsets, glyph)) {
                if (glyphs.Add(component)) queue.Enqueue(component);
            }
        }
    }

    private static IEnumerable<int> ReadComponents(byte[] data, int glyf, uint[] offsets, int glyph) {
        if (glyph < 0 || glyph >= offsets.Length - 1 || offsets[glyph + 1] <= offsets[glyph]) yield break;
        int cursor = checked(glyf + (int)offsets[glyph]);
        int length = checked((int)(offsets[glyph + 1] - offsets[glyph]));
        EnsureRange(data, cursor, length);
        int end = cursor + length;
        // A negative contour count marks a composite glyph.
        if (length < 10 || ReadUInt16(data, cursor) < 0x8000) yield break;
        cursor += 10;
        while (cursor + 4 <= end) {
            int flags = ReadUInt16(data, cursor);
            yield return ReadUInt16(data, cursor + 2);
            cursor += 4 + ((flags & 0x0001) != 0 ? 4 : 2);
            if ((flags & 0x0008) != 0) cursor += 2;
            else if ((flags & 0x0040) != 0) cursor += 4;
            else if ((flags & 0x0080) != 0) cursor += 8;
            if ((flags & 0x0020) == 0) yield break;
        }
    }

    internal static byte[] BuildGlyf(byte[] data, int glyf, uint[] offsets, ISet<int> glyphs, out uint[] subsetOffsets) {
        subsetOffsets = new uint[offsets.Length];
        using var output = new MemoryStream();
        for (int glyph = 0; glyph < offsets.Length - 1; glyph++) {
            subsetOffsets[glyph] = checked((uint)output.Length);
            if (!glyphs.Contains(glyph) || offsets[glyph + 1] <= offsets[glyph]) continue;
            int start = checked(glyf + (int)offsets[glyph]);
            int length = checked((int)(offsets[glyph + 1] - offsets[glyph]));
            EnsureRange(data, start, length);
            output.Write(data, start, length);
            while (output.Length % 4 != 0) output.WriteByte(0);
            // Damaged offsets can name the same outlines many times.
            if (output.Length > data.Length + offsets.Length * 4L) throw new NotSupportedException("The TrueType glyph offsets repeat their data.");
        }
        subsetOffsets[offsets.Length - 1] = checked((uint)output.Length);
        return output.ToArray();
    }

    internal static byte[] BuildLoca(uint[] offsets, bool longFormat) {
        var result = new byte[offsets.Length * (longFormat ? 4 : 2)];
        for (int index = 0; index < offsets.Length; index++) {
            uint offset = offsets[index];
            if (longFormat) {
                OfficeTrueTypeFont.PutUInt16(result, index * 4, (int)(offset >> 16));
                OfficeTrueTypeFont.PutUInt16(result, index * 4 + 2, (int)(offset & 0xFFFF));
            } else {
                if ((offset & 1) != 0 || offset / 2 > ushort.MaxValue)
                    throw new NotSupportedException("TrueType short loca offsets exceed the supported subset range.");
                OfficeTrueTypeFont.PutUInt16(result, index * 2, (int)(offset / 2));
            }
        }
        return result;
    }

    private static int ReadUInt16(byte[] data, int offset) => (data[offset] << 8) | data[offset + 1];

    private static void EnsureRange(byte[] data, int offset, int length) {
        if (offset < 0 || length < 0 || offset > data.Length - length)
            throw new NotSupportedException("The TrueType glyph data is truncated.");
    }
}
