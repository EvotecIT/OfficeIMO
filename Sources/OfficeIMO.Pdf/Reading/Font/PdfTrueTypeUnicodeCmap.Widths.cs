namespace OfficeIMO.Pdf;

internal static partial class PdfTrueTypeUnicodeCmap {
    /// <summary>
    /// Replaces the advances of glyphs that the PDF declares another width for. The declared width moves the text
    /// position (ISO 32000-1, 9.7.4.3), and layout with the program's own advances would stretch or shift the glyphs of a run.
    /// Returns null when no declared width differs.
    /// </summary>
    private static byte[]? TryApplyDeclaredWidths(byte[] program, List<(string Tag, int Offset, int Length)> tables, int glyphCount,
        Func<int, int> glyphForCode, IEnumerable<(int Code, double Width)> widths) {
        (_, int head, int headLength) = tables.Find(static table => table.Tag == "head");
        (_, int hhea, int hheaLength) = tables.Find(static table => table.Tag == "hhea");
        (_, int hmtx, int hmtxLength) = tables.Find(static table => table.Tag == "hmtx");
        if (headLength < 20 || hheaLength < 36) return null;
        int unitsPerEm = ReadUInt16(program, head + 18), metrics = Math.Min(ReadUInt16(program, hhea + 34), hmtxLength / 4);
        if (unitsPerEm == 0 || metrics == 0) return null;

        double unit = unitsPerEm / 1000D;
        // Several codes can select one glyph and only some of them are used. A width close to the program's own
        // settles it, otherwise the first one above zero does.
        var declared = new Dictionary<int, double>();
        foreach ((int code, double width) in widths) {
            if (!(width >= 0D) || width * unit > ushort.MaxValue) continue;
            int glyph = glyphForCode(code);
            if (glyph <= 0 || glyph >= glyphCount) continue;
            if (!declared.TryGetValue(glyph, out double known) || known == 0D ||
                Difference(glyph, width) <= unit * 5D && Difference(glyph, width) < Difference(glyph, known)) declared[glyph] = width;
        }
        // Widths are declared in thousandths of the em, so the program's finer value stands when they agree.
        if (declared.All(entry => Agrees(entry.Key, entry.Value))) return null;
        var advances = new int[glyphCount];
        for (int glyph = 0; glyph < glyphCount; glyph++) {
            advances[glyph] = declared.TryGetValue(glyph, out double width) && !Agrees(glyph, width)
                ? (int)Math.Round(width * unit) : ReadAdvance(glyph);
        }

        var newHmtx = new byte[glyphCount * 4];
        int maximum = 0;
        for (int glyph = 0; glyph < glyphCount; glyph++) {
            maximum = Math.Max(maximum, advances[glyph]);
            WriteUInt16(newHmtx, glyph * 4, (ushort)advances[glyph]);
            int bearing = hmtx + (glyph < metrics ? glyph * 4 + 2 : metrics * 4 + (glyph - metrics) * 2);
            if (bearing + 2 <= hmtx + hmtxLength) WriteUInt16(newHmtx, glyph * 4 + 2, (ushort)ReadUInt16(program, bearing));
        }
        var newHhea = new byte[hheaLength];
        Buffer.BlockCopy(program, hhea, newHhea, 0, hheaLength);
        WriteUInt16(newHhea, 10, (ushort)maximum);
        WriteUInt16(newHhea, 34, (ushort)glyphCount);
        return Assemble(tables.Select(table => table.Tag switch {
            "hmtx" => (table.Tag, newHmtx, 0, newHmtx.Length),
            "hhea" => (table.Tag, newHhea, 0, newHhea.Length),
            _ => (table.Tag, program, table.Offset, table.Length)
        }).ToList(), ReadUInt32(program, 0) == OpenTypeCffFlavor ? OpenTypeCffFlavor : 0x00010000U);

        bool Agrees(int glyph, double width) => Difference(glyph, width) <= unit * 1.5D;

        double Difference(int glyph, double width) => Math.Abs(ReadAdvance(glyph) - width * unit);

        int ReadAdvance(int glyph) => ReadUInt16(program, hmtx + Math.Min(glyph, metrics - 1) * 4);
    }
}
