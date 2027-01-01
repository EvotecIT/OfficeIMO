using System.Text;

namespace OfficeIMO.Pdf;

// Subsets in existing files leave out the cmap, use rare subtable formats or carry damaged table records.
// Viewers still draw them, so these readers recover what the outlines need.
internal static partial class PdfTrueTypeUnicodeCmap {
    private static readonly string[] TrueTypeOutlineTables = { "glyf", "head", "hhea", "hmtx", "loca", "maxp" };
    private static readonly string[] CffOutlineTables = { "CFF ", "head", "hhea", "hmtx", "maxp" };

    private static bool HasOutlineTables(byte[] program, List<(string Tag, int Offset, int Length)> tables) =>
        Array.TrueForAll(OutlineTables(program), required =>
            tables.Exists(table => string.Equals(table.Tag, required, StringComparison.Ordinal)));

    private static string[] OutlineTables(byte[] program) =>
        ReadUInt32(program, 0) == OpenTypeCffFlavor ? CffOutlineTables : TrueTypeOutlineTables;

    /// <summary>
    /// Returns the program without records that point outside the data, repeat a tag or, when the tables overlap,
    /// describe something other than outlines. A last table cut short keeps the bytes that are there. Returns null
    /// when an outline table is missing.
    /// </summary>
    private static byte[]? TryRepairTables(byte[] program) {
        if (program.Length < 12) return null;
        uint flavor = ReadUInt32(program, 0);
        if (flavor != 0x00010000 && flavor != 0x74727565 && flavor != OpenTypeCffFlavor) return null;
        int count = ReadUInt16(program, 4);
        if (count == 0 || count > 512 || 12 + count * 16 > program.Length) return null;
        string[] outlines = OutlineTables(program);
        var kept = new Dictionary<string, (string Tag, byte[] Source, int Offset, int Length)>(StringComparer.Ordinal);
        for (int pass = 0; pass < 2; pass++) {
            kept.Clear();
            long copied = 0;
            for (int index = 0; index < count; index++) {
                int record = 12 + index * 16;
                string tag = Encoding.ASCII.GetString(program, record, 4);
                uint offset = ReadUInt32(program, record + 8), length = ReadUInt32(program, record + 12);
                if (offset >= (uint)program.Length || length == 0 || kept.ContainsKey(tag)) continue;
                bool outline = Array.IndexOf(outlines, tag) >= 0;
                if (length > (uint)program.Length - offset) {
                    if (!outline) continue;
                    length = (uint)program.Length - offset;
                }
                if (pass == 1 && !outline && tag != "cmap") continue;
                kept.Add(tag, (tag, program, (int)offset, (int)length));
                copied += length;
            }
            if (copied <= program.Length) break;
            if (pass == 1) return null;
        }
        if (!Array.TrueForAll(outlines, kept.ContainsKey)) return null;
        if (flavor == OpenTypeCffFlavor) ExtendMetricsToCffGlyphs(kept);
        var bodies = kept.Values.ToList();
        bodies.Sort(static (left, right) => string.CompareOrdinal(left.Tag, right.Tag));
        return Assemble(bodies, flavor == OpenTypeCffFlavor ? OpenTypeCffFlavor : 0x00010000U);
    }

    /// <summary>A subset can keep all CFF outlines but only its own metrics; the other glyphs then repeat the last advance.</summary>
    private static void ExtendMetricsToCffGlyphs(Dictionary<string, (string Tag, byte[] Source, int Offset, int Length)> tables) {
        (_, byte[] source, int cff, int cffLength) = tables["CFF "];
        var outlines = new byte[cffLength];
        Buffer.BlockCopy(source, cff, outlines, 0, cffLength);
        (_, _, int maxp, int maxpLength) = tables["maxp"];
        (_, _, int hmtx, int hmtxLength) = tables["hmtx"];
        if (maxpLength < 6 || PdfCffFontProgram.TryParse(outlines) is not PdfCffFontProgram program) return;
        int missing = program.GlyphCount - ReadUInt16(source, maxp + 4);
        if (missing <= 0) return;
        var glyphs = new byte[maxpLength];
        Buffer.BlockCopy(source, maxp, glyphs, 0, maxpLength);
        WriteUInt16(glyphs, 4, (ushort)program.GlyphCount);
        // The added entries are left side bearings of zero, which CFF outlines do not use.
        var metrics = new byte[hmtxLength + missing * 2];
        Buffer.BlockCopy(source, hmtx, metrics, 0, hmtxLength);
        tables["maxp"] = ("maxp", glyphs, 0, glyphs.Length);
        tables["hmtx"] = ("hmtx", metrics, 0, metrics.Length);
    }

    /// <summary>
    /// Writes the glyphs in index order when the loca offsets go backwards: a subset that kept its glyphs in another
    /// order has valid starts, and each outline ends where the next one stored begins. Returns null when loca is in order.
    /// </summary>
    private static byte[]? TryOrderGlyphData(byte[] program, List<(string Tag, int Offset, int Length)> tables) {
        int locaIndex = tables.FindIndex(static table => table.Tag == "loca"), glyfIndex = tables.FindIndex(static table => table.Tag == "glyf");
        if (locaIndex < 0 || glyfIndex < 0) return null;
        (_, int loca, int locaLength) = tables[locaIndex];
        (_, int glyf, int glyfLength) = tables[glyfIndex];
        (_, int head, int headLength) = tables.Find(static table => table.Tag == "head");
        (_, int maxp, int maxpLength) = tables.Find(static table => table.Tag == "maxp");
        if (headLength < 54 || maxpLength < 6) return null;
        bool wide = ReadUInt16(program, head + 50) != 0;
        int count = Math.Min(ReadUInt16(program, maxp + 4), locaLength / (wide ? 4 : 2) - 1);
        if (count <= 0) return null;
        var offsets = new long[count + 1];
        bool inOrder = true;
        for (int index = 0; index <= count; index++) {
            offsets[index] = wide ? ReadUInt32(program, loca + index * 4) : ReadUInt16(program, loca + index * 2) * 2L;
            inOrder &= index == 0 || offsets[index] >= offsets[index - 1];
        }
        if (inOrder) return null;
        long[] starts = offsets.Where(offset => offset < glyfLength).Distinct().OrderBy(static offset => offset).ToArray();
        var outlines = new List<(int Offset, int Length)>(count);
        var newLoca = new byte[(count + 1) * 4];
        long total = 0;
        for (int index = 0; index < count; index++) {
            WriteUInt32(newLoca, index * 4, (uint)total);
            int length = 0, at = Array.BinarySearch(starts, offsets[index]);
            if (at >= 0 && offsets[index] != offsets[index + 1])
                length = (int)((at + 1 < starts.Length ? starts[at + 1] : glyfLength) - offsets[index]);
            outlines.Add(((int)Math.Min(offsets[index], glyfLength), length));
            total += (length + 3) & ~3;
        }
        // Glyphs that share a start copy it again; more than a few times the table is no font.
        if (total > glyfLength * 4L + count * 4L) return null;
        WriteUInt32(newLoca, count * 4, (uint)total);
        var newGlyf = new byte[(int)total];
        for (int index = 0; index < count; index++)
            Buffer.BlockCopy(program, glyf + outlines[index].Offset, newGlyf, (int)ReadUInt32(newLoca, index * 4), outlines[index].Length);
        var newHead = new byte[headLength];
        Buffer.BlockCopy(program, head, newHead, 0, headLength);
        WriteUInt16(newHead, 50, 1);
        var segments = tables.Select(table => table.Tag switch {
            "glyf" => (table.Tag, newGlyf, 0, newGlyf.Length),
            "loca" => (table.Tag, newLoca, 0, newLoca.Length),
            "head" => (table.Tag, newHead, 0, newHead.Length),
            _ => (table.Tag, program, table.Offset, table.Length)
        }).ToList();
        return Assemble(segments, 0x00010000U);
    }

    // The glyph a simple font paints for a code: its cmaps first, then what viewers fall back to.
    private static int SelectSimpleGlyph(byte[] program, byte code, int? symbolic, int? macintosh, int? unicode, bool isSymbolic,
        Func<byte, string> decodeEncoding, Lazy<Dictionary<int, int>> postGlyphs) {
        int glyph = ResolveGlyph(program, code, symbolic, macintosh, unicode, isSymbolic, decodeEncoding);
        if (glyph > 0) return glyph;
        bool named = TryGetLookupScalar(decodeEncoding(code), out int scalar);
        // A symbolic font whose only cmap is a Unicode one has no other table to select through.
        if (isSymbolic && unicode.HasValue && !symbolic.HasValue && !macintosh.HasValue) {
            if (named) glyph = LookupSubtable(program, unicode.Value, scalar);
            if (glyph == 0) glyph = LookupSubtable(program, unicode.Value, code);
            if (glyph > 0) return glyph;
        }
        bool hasCmap = symbolic.HasValue || macintosh.HasValue || unicode.HasValue;
        if (named && (!isSymbolic || !hasCmap) && postGlyphs.Value.TryGetValue(scalar, out glyph)) return glyph;
        return !hasCmap && postGlyphs.Value.Count == 0 ? code : 0;
    }

    // Characters of the standard Macintosh glyph order after the MacRoman range (Apple TrueType Reference Manual, post).
    private const string MacGlyphOrderTail =
        "\u0141\u0142\u0160\u0161\u017D\u017E\u00A6\u00D0\u00F0\u00DD\u00FD\u00DE\u00FE\u2212\u00D7\u00B9\u00B2\u00B3\u00BD\u00BC\u00BE" +
        "\u20A3\u011E\u011F\u0130\u015E\u015F\u0106\u0107\u010C\u010D\u0111";

    /// <summary>Characters named by the post table, each with its first glyph. The large signs of fonts for formulas come after the plain ones.</summary>
    internal static Dictionary<int, int> ReadPostGlyphs(byte[] program, List<(string Tag, int Offset, int Length)> tables, int glyphCount) {
        var glyphs = new Dictionary<int, int>();
        (string? tag, int post, int length) = tables.Find(static table => string.Equals(table.Tag, "post", StringComparison.Ordinal));
        if (tag == null || length < 32) return glyphs;
        uint version = ReadUInt32(program, post);
        if (version == 0x00010000) {
            for (int glyph = 3; glyph < Math.Min(glyphCount, 258); glyph++) Add(MacGlyphScalar(glyph), glyph);
            return glyphs;
        }
        if (version != 0x00020000 || length < 34) return glyphs;
        int declared = ReadUInt16(program, post + 32), count = Math.Min(declared, glyphCount);
        int names = post + 34 + declared * 2, end = post + length;
        if (names > end) return glyphs;
        var custom = new List<(int Scalar, bool Sized)>();
        for (int cursor = names; cursor < end;) {
            int size = program[cursor++];
            if (size > end - cursor) break;
            string name = Encoding.ASCII.GetString(program, cursor, size);
            custom.Add(ResourceResolver.TryDecodeGlyphName(name, out string? text) && text != null && TryGetSingleScalar(text, out int scalar)
                ? (scalar, ResourceResolver.TryDecodeSizedMathGlyphName(name, out _)) : (0, false));
            cursor += size;
        }
        var sized = new List<(int Scalar, int Glyph)>();
        for (int glyph = 1; glyph < count; glyph++) {
            int name = ReadUInt16(program, post + 34 + glyph * 2);
            if (name < 258) Add(MacGlyphScalar(name), glyph);
            else if (name - 258 < custom.Count) {
                if (custom[name - 258].Sized) sized.Add((custom[name - 258].Scalar, glyph));
                else Add(custom[name - 258].Scalar, glyph);
            }
        }
        foreach ((int scalar, int glyph) in sized) Add(scalar, glyph);
        return glyphs;

        void Add(int scalar, int glyph) {
            if (scalar > 0 && !glyphs.ContainsKey(scalar)) glyphs.Add(scalar, glyph);
        }
    }

    // Glyphs 3 to 97 follow ASCII from the space and 98 to 225 the upper half of MacRoman.
    private static int MacGlyphScalar(int index) => index switch {
        < 3 => 0,
        < 98 => index + 29,
        189 => 0xA4, // The currency sign, which MacRoman replaced with the euro.
        < 226 => PdfMacRomanEncoding.Decode(new[] { (byte)(index + 30) })[0],
        _ => index - 226 < MacGlyphOrderTail.Length ? MacGlyphOrderTail[index - 226] : 0
    };
}
