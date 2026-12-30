using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    private byte[] BuildSubsetFontFileUncached(int[] usedGlyphIds, bool compact, out int[]? glyphOrder, byte[]? replacementCmap = null) {
        glyphOrder = null;
        if (_instanceSource != null) {
            return Parse(_instanceSource.BuildInstanceWithGlyphs(usedGlyphIds), FontName).BuildSubsetFontFileUncached(usedGlyphIds, compact, out glyphOrder, replacementCmap);
        }
        if (SubsettingForbidden) {
            // The licence requires the whole program: keep every glyph under its original id, replacing only a cmap that a
            // symbolic font needs to be addressed by code.
            if (replacementCmap is null) return _data.ToArray();
            usedGlyphIds = Enumerable.Range(0, GlyphCount).ToArray();
            compact = false;
        }

        var glyphs = new SortedSet<int>(usedGlyphIds);
        if (!_tables.TryGetValue("glyf", out TableRecord originalGlyf) ||
            !_tables.TryGetValue("loca", out TableRecord originalLoca)) {
            return _data.ToArray();
        }

        glyphs.Add(0);
        uint[] locaOffsets = ReadLocaOffsets();
        OfficeTrueTypeGlyphSubset.AddCompositeComponents(_data, originalGlyf.Offset, locaOffsets, glyphs);
        if (compact && usedGlyphIds.Length > 0) return BuildCompactSubset(glyphs, out glyphOrder);

        byte[] glyf = OfficeTrueTypeGlyphSubset.BuildGlyf(_data, originalGlyf.Offset, locaOffsets, glyphs, out uint[] subsetLocaOffsets);
        byte[] loca = OfficeTrueTypeGlyphSubset.BuildLoca(subsetLocaOffsets, UsesLongLoca);

        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, TableRecord> table in _tables) {
            if (!RetainSubsetTable(table.Key)) continue;
            tables[table.Key] = table.Key switch {
                "glyf" => glyf,
                "loca" => loca,
                "cmap" when replacementCmap is not null => replacementCmap,
                _ => CopyTableData(table.Value)
            };
        }

        if (replacementCmap is null && tables.Count == _tables.Count &&
            glyf.Length >= originalGlyf.Length &&
            loca.Length >= originalLoca.Length) {
            return _data.ToArray();
        }

        return OfficeTrueTypeFont.WriteFontFile(tables);
    }

    private static bool RetainSubsetTable(string tag) => tag switch {
        "OS/2" or
        "cmap" or
        "cvt " or
        "fpgm" or
        "gasp" or
        "glyf" or
        "head" or
        "hhea" or
        "hmtx" or
        "loca" or
        "maxp" or
        "name" or
        "post" or
        "prep" => true,
        _ => false
    };

    private bool UsesLongLoca => ReadInt16(_data, GetTable(_tables, "head").Offset + 50) switch {
        0 => false,
        1 => true,
        _ => throw new NotSupportedException("TrueType font has an unsupported loca index format.")
    };

    private uint[] ReadLocaOffsets() {
        TableRecord loca = GetTable(_tables, "loca");
        return OfficeTrueTypeGlyphSubset.ReadLoca(_data, loca.Offset, GlyphCount, UsesLongLoca);
    }

    private byte[] CopyTableData(TableRecord table) {
        var bytes = new byte[table.Length];
        Buffer.BlockCopy(_data, table.Offset, bytes, 0, table.Length);
        return bytes;
    }

    private static void Pad(MemoryStream output, int multiple) {
        while (output.Length % multiple != 0) {
            output.WriteByte(0);
        }
    }

    private static void WriteUInt16(MemoryStream output, ushort value) {
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)(value & 0xFF));
    }

    private static void WriteUInt32(MemoryStream output, uint value) {
        output.WriteByte((byte)((value >> 24) & 0xFF));
        output.WriteByte((byte)((value >> 16) & 0xFF));
        output.WriteByte((byte)((value >> 8) & 0xFF));
        output.WriteByte((byte)(value & 0xFF));
    }

    private static void WriteUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)((value >> 24) & 0xFF);
        data[offset + 1] = (byte)((value >> 16) & 0xFF);
        data[offset + 2] = (byte)((value >> 8) & 0xFF);
        data[offset + 3] = (byte)(value & 0xFF);
    }
}
