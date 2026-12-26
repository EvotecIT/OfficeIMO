using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Gives embedded simple TrueType programs a Unicode cmap for drawing-scene glyph lookup.
/// </summary>
/// <remarks>
/// A PDF simple TrueType font selects glyphs by character code through a (3,0) symbolic or (1,0)
/// Macintosh cmap (ISO 32000-1, 9.6.6.4). Some producers provide only a Unicode cmap, in which case
/// the PDF encoding's glyph name supplies the lookup scalar. Drawing scenes carry Unicode text, so a program without a
/// Unicode subtable cannot resolve the glyph; a program with one can resolve a different glyph.
/// This helper maps each code's decoded text to the glyph that code paints and rebuilds the cmap.
/// </remarks>
internal static partial class PdfTrueTypeUnicodeCmap {
    // Private provenance for inked glyph zero aliases. Ordinary font cmaps can map a missing
    // character to glyph zero too; only PDF-selected aliases may paint that outline.
    private const string PaintedNotdefTable = OfficeOpenTypeCmap.PaintedNotdefTable;
    private const uint ChecksumMagic = 0xB1B0AFBA;
    private const int SymbolicFlag = 1 << 2;

    /// <summary>Returns a drawing program with a synthesized Unicode cmap, or null when none is needed or possible.</summary>
    /// <param name="font">The PDF font resource whose encoding and ToUnicode map describe the program codes.</param>
    /// <param name="program">The decoded embedded TrueType program.</param>
    /// <param name="cidToGlyphMap">A CIDFontType2 CIDToGIDMap (empty for identity), or null for simple fonts.</param>
    /// <param name="declaredWidths">Widths in thousandths of the em that the PDF declares for character codes or CIDs.</param>
    internal static PdfDrawingFontProgram? TryCreate(PdfFontResource font, byte[] program, byte[]? cidToGlyphMap,
        IEnumerable<(int Code, double Width)>? declaredWidths = null) {
        long originalByteCount = program.LongLength;
        if (!TryReadTables(program, out List<(string Tag, int Offset, int Length)> tables)) {
            if (TryRepairTables(program) is not byte[] repaired || !TryReadTables(repaired, out tables)) return null;
            program = repaired;
        }
        if (!HasOutlineTables(program, tables)) return null;
        if (TryOrderGlyphData(program, tables) is byte[] ordered && TryReadTables(ordered, out tables)) program = ordered;
        int cmapIndex = tables.FindIndex(static table => string.Equals(table.Tag, "cmap", StringComparison.Ordinal));
        int? symbolic = null;
        int? macintosh = null;
        int? unicode = null;
        if (cmapIndex >= 0 &&
            !TryReadCodeSubtables(program, tables[cmapIndex].Offset, tables[cmapIndex].Length, out symbolic, out macintosh, out unicode)) return null;
        int glyphCount = ReadGlyphCount(program, tables);
        Func<int, bool> isEmptyGlyph;
        if (ReadUInt32(program, 0) == OpenTypeCffFlavor) {
            if (PdfCffFontProgram.TryExtractOpenTypeCff(program) is not byte[] outlines ||
                PdfCffFontProgram.TryParse(outlines) is not PdfCffFontProgram cff) return null;
            isEmptyGlyph = cff.IsEmptyGlyph;
        } else {
            isEmptyGlyph = CreateEmptyGlyphTest(program, tables, glyphCount);
        }

        SortedList<int, int>? mappings;
        Func<int, int> glyphForCode;
        if (cidToGlyphMap != null) {
            // CIDFontType2 glyphs are selected only through CIDToGIDMap; an embedded Unicode cmap need
            // not describe what the page paints, so always derive the drawing cmap from the PDF.
            mappings = CreateCidMappings(font, cidToGlyphMap, glyphCount, isEmptyGlyph);
            glyphForCode = cid => GlyphForCid(cidToGlyphMap, cid, glyphCount);
        } else if (string.Equals(font.FontSubtype, "TrueType", StringComparison.Ordinal) &&
            font.EmbeddedProgramSubtype is "TrueType" or "OpenType") {
            // PDF character codes select through the symbolic or Macintosh table. A Unicode
            // subtable can name a different glyph than the one that the PDF actually paints.
            bool isSymbolic = ((font.FontDescriptorFlags ?? SymbolicFlag) & SymbolicFlag) != 0;
            Func<byte, string> decodeEncoding = ResourceResolver.CreateSimpleEncodingDecoder(font);
            byte[] selected = program;
            var postGlyphs = new Lazy<Dictionary<int, int>>(() => ReadPostGlyphs(selected, tables, glyphCount));
            glyphForCode = code => code is < 0 or > 255 ? 0
                : SelectSimpleGlyph(selected, (byte)code, symbolic, macintosh, unicode, isSymbolic, decodeEncoding, postGlyphs);
            mappings = CreateSimpleMappings(font, glyphForCode, glyphCount, isEmptyGlyph);
        } else {
            return null;
        }
        if (mappings == null || mappings.Count == 0) return null;
        byte[] spaced = declaredWidths == null ? program
            : TryApplyDeclaredWidths(program, tables, glyphCount, glyphForCode, declaredWidths) ?? program;
        byte[]? rebuilt = Rebuild(spaced, mappings);
        return rebuilt == null ? null : new PdfDrawingFontProgram(rebuilt, mappings, glyphForCode, isEmptyGlyph,
            cidToGlyphMap, originalProgramByteCount: Math.Max(originalByteCount, program.LongLength), codeMap: GetCodeMap(font, cidToGlyphMap));
    }

    /// <summary>Returns the program with additional Unicode-to-glyph mappings, keeping existing entries.</summary>
    internal static byte[]? TryAddMappings(PdfDrawingFontProgram source, IReadOnlyDictionary<int, int> additions) {
        var merged = new SortedList<int, int>();
        foreach (KeyValuePair<int, int> existing in source.UnicodeGlyphs) merged.Add(existing.Key, existing.Value);
        // Ascending keys keep the insertions cheap when a page adds many characters.
        foreach (KeyValuePair<int, int> addition in additions.OrderBy(static addition => addition.Key)) {
            if (!merged.ContainsKey(addition.Key)) merged.Add(addition.Key, addition.Value);
        }
        return merged.Count == source.UnicodeGlyphs.Count ? null : Rebuild(source.Program, merged);
    }

    private static int GlyphForCid(byte[] cidToGlyphMap, int cid, int glyphCount) {
        int glyph = cidToGlyphMap.Length == 0
            ? cid
            : cid >= 0 && 2 * cid + 1 < cidToGlyphMap.Length ? (cidToGlyphMap[2 * cid] << 8) | cidToGlyphMap[2 * cid + 1] : 0;
        return glyph > 0 && glyph < glyphCount ? glyph : 0;
    }

    private static byte[]? Rebuild(byte[] program, SortedList<int, int> mappings) {
        if (mappings.Count > OfficeOpenTypeCmap.MaximumFormat12Groups) return null;
        if (!TryReadTables(program, out List<(string Tag, int Offset, int Length)> tables)) return null;
        var bodies = new List<(string Tag, byte[] Source, int Offset, int Length)>(tables.Count + 1);
        foreach (var table in tables) {
            if (string.Equals(table.Tag, "cmap", StringComparison.Ordinal) ||
                string.Equals(table.Tag, PaintedNotdefTable, StringComparison.Ordinal)) continue;
            bodies.Add((table.Tag, program, table.Offset, table.Length));
        }
        byte[] cmap = BuildUnicodeCmap(mappings);
        bodies.Add(("cmap", cmap, 0, cmap.Length));
        int[] paintedNotdefScalars = mappings.Where(static pair => pair.Value == 0).Select(static pair => pair.Key).ToArray();
        if (paintedNotdefScalars.Length > 0) {
            using var provenance = new MemoryStream();
            WriteUInt32(provenance, (uint)paintedNotdefScalars.Length);
            foreach (int scalar in paintedNotdefScalars) WriteUInt32(provenance, (uint)scalar);
            byte[] provenanceBytes = provenance.ToArray();
            bodies.Add((PaintedNotdefTable, provenanceBytes, 0, provenanceBytes.Length));
        }
        bodies.Sort(static (left, right) => string.CompareOrdinal(left.Tag, right.Tag));
        bool cff = ReadUInt32(program, 0) == OpenTypeCffFlavor;
        byte[] rebuilt = Assemble(bodies, cff ? OpenTypeCffFlavor : 0x00010000U);
        return IsLoadable(rebuilt, cff) ? rebuilt : null;
    }

    private static SortedList<int, int> CreateSimpleMappings(PdfFontResource font, Func<int, int> glyphForCode,
        int glyphCount, Func<int, bool> isEmptyGlyph) {
        Func<byte[], int, string> decodeText = ResourceResolver.CreateBudgetedDecoder(font);
        var mappings = new SortedList<int, int>();
        int fallbackGlyph = -1;
        for (int code = 0; code < 256; code++) {
            int glyph = glyphForCode(code);
            if (glyph >= glyphCount || glyph == 0 && isEmptyGlyph(0)) continue;
            if (fallbackGlyph < 0 && !isEmptyGlyph(glyph)) fallbackGlyph = glyph;
            string text;
            try {
                text = decodeText(new[] { (byte)code }, 8);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                continue;
            }
            if (!TryGetSingleScalar(text, out int scalar) || mappings.ContainsKey(scalar) ||
                IsWhiteSpaceScalar(scalar) && !isEmptyGlyph(glyph)) continue;
            mappings.Add(scalar, glyph);
        }
        // A simple subset may contain only clusters or inked codes mapped to whitespace.
        // A private-use seed registers the face; the painted-run mapper assigns exact aliases.
        if (mappings.Count == 0 && fallbackGlyph >= 0) mappings.Add(0xE000, fallbackGlyph);
        return mappings;
    }

    /// <summary>The CIDs that the codes of a font paint through its predefined CMap, with the text of those codes.</summary>
    private static IEnumerable<KeyValuePair<int, string>> EnumeratePaintedCids(ToUnicodeCMap cmap, PdfPredefinedCMap codeMap) {
        foreach (KeyValuePair<string, string> mapping in cmap.Mappings) {
            if (mapping.Key.Length is < 2 or > 8 || (mapping.Key.Length & 1) != 0 ||
                !codeMap.TryGetPaintedCid(ParseHexCode(mapping.Key), 0, mapping.Key.Length / 2, out int cid)) continue;
            yield return new KeyValuePair<int, string>(cid, mapping.Value);
        }
    }

    private static byte[] ParseHexCode(string hex) {
        var code = new byte[hex.Length / 2];
        for (int index = 0; index < code.Length; index++) {
            code[index] = (byte)((HexValue(hex[2 * index]) << 4) | HexValue(hex[2 * index + 1]));
        }
        return code;

        // ToUnicode keys are formatted hexadecimal digits.
        static int HexValue(char digit) => digit <= '9' ? digit - '0' : (digit | 0x20) - 'a' + 10;
    }

    // The code-to-CID map of a composite font whose predefined CMap is not Identity; null otherwise.
    private static PdfPredefinedCMap? GetCodeMap(PdfFontResource font, byte[]? cidToGlyphMap) =>
        cidToGlyphMap != null && font.PredefinedCMap is Lazy<PdfPredefinedCMap> predefined &&
        !ReferenceEquals(predefined.Value, PdfPredefinedCMap.Empty) ? predefined.Value : null;

    // A CID font selects glyphs by CID through CIDToGIDMap. With an Identity encoding the two-byte code
    // is the CID; a predefined CMap selects the CID from the code. ToUnicode gives the text a code paints,
    // or, without it, the Adobe collection's Unicode map gives the text of each CID.
    private static SortedList<int, int>? CreateCidMappings(PdfFontResource font, byte[] cidToGlyphMap, int glyphCount,
        Func<int, bool> isEmptyGlyph) {
        PdfPredefinedCMap? codeMap = GetCodeMap(font, cidToGlyphMap);
        bool identity = string.Equals(font.Encoding, "Identity-H", StringComparison.Ordinal) ||
            string.Equals(font.Encoding, "Identity-V", StringComparison.Ordinal);
        if (codeMap == null && !identity) return null;
        var entries = new List<(int Cid, int Scalar)>();
        int fallbackGlyph = -1;
        if (codeMap != null && (!font.HasToUnicode || font.CMap == null)) {
            foreach ((int Cid, int Scalar) entry in codeMap.EnumerateCollectionScalars()) {
                int paintedGlyph = GlyphForCid(cidToGlyphMap, entry.Cid, glyphCount);
                if (paintedGlyph == 0) continue;
                if (fallbackGlyph < 0 && !isEmptyGlyph(paintedGlyph)) fallbackGlyph = paintedGlyph;
                if (entry.Scalar > 0) entries.Add(entry);
            }
        } else {
            foreach (KeyValuePair<int, string> mapping in codeMap != null
                ? EnumeratePaintedCids(font.CMap!, codeMap)
                : font.CMap?.TwoByteMappings ?? Enumerable.Empty<KeyValuePair<int, string>>()) {
                int paintedGlyph = GlyphForCid(cidToGlyphMap, mapping.Key, glyphCount);
                if (fallbackGlyph < 0 && !isEmptyGlyph(paintedGlyph)) fallbackGlyph = paintedGlyph;
                if (!TryGetSingleScalar(mapping.Value, out int scalar)) continue;
                entries.Add((mapping.Key, scalar));
            }
        }
        if (codeMap != null) entries.Sort(static (left, right) => left.Cid.CompareTo(right.Cid));

        // Several glyphs can decode to one letter (shaped contextual forms). The first keeps the
        // base letter; drawings add presentation-form entries for the forms a page paints.
        // Producers map colour-font layers and other inked glyphs to a space; whitespace must
        // only select an empty glyph, or every space in the font would paint that ink.
        bool skipsNotdef = isEmptyGlyph(0);
        var candidates = new List<long>(entries.Count);
        for (int index = 0; index < entries.Count; index++) {
            (int cid, int scalar) = entries[index];
            int glyph = GlyphForCid(cidToGlyphMap, cid, glyphCount);
            if (glyph == 0 && skipsNotdef || IsWhiteSpaceScalar(scalar) && !isEmptyGlyph(glyph)) continue;
            candidates.Add((long)scalar << 32 | (uint)index);
        }
        // A font can map tens of thousands of characters, and a sorted list only appends ascending ones cheaply.
        candidates.Sort();
        var mappings = new SortedList<int, int>(candidates.Count);
        int previous = -1;
        foreach (long candidate in candidates) {
            int scalar = (int)(candidate >> 32);
            if (scalar == previous) continue;
            previous = scalar;
            mappings.Add(scalar, GlyphForCid(cidToGlyphMap, entries[unchecked((int)candidate)].Cid, glyphCount));
        }
        // A subset can contain only clusters, undecoded glyphs, or inked whitespace. Seed one private-use entry so the
        // drawing font is registered; the painted-glyph mapper assigns aliases for each run.
        mappings.TrimExcess();
        if (mappings.Count > 0) return mappings;
        return fallbackGlyph >= 0 ? new SortedList<int, int> { [0xE000] = fallbackGlyph } : SeedMapping(glyphCount, isEmptyGlyph);
    }

    private static int ResolveGlyph(byte[] data, byte code, int? symbolic, int? macintosh, int? unicode, bool isSymbolic,
        Func<byte, string> decodeEncoding) {
        // ISO 32000-1, 9.6.6.4: the character that the encoding names selects through the Unicode subtable first.
        if (!isSymbolic && unicode.HasValue && TryGetLookupScalar(decodeEncoding(code), out int scalar)) {
            int glyph = LookupSubtable(data, unicode.Value, scalar);
            if (glyph > 0) return glyph;
        }
        if (!isSymbolic && macintosh.HasValue) {
            // A nonsymbolic font selects its PDF-encoded name through Mac Roman before any
            // symbolic table, even when the same program also carries a (3,0) subtable.
            string named = decodeEncoding(code);
            // PDF glyph names /fi and /fl decode to editable clusters, while cmap entries
            // identify their single painted ligature glyph with the compatibility scalar.
            char lookup = named switch { "fi" => '\uFB01', "fl" => '\uFB02', _ => named.Length == 1 ? named[0] : '\0' };
            if (lookup != '\0' && PdfMacRomanEncoding.TryEncode(lookup, out byte macCode)) {
                int glyph = LookupSubtable(data, macintosh.Value, macCode);
                if (glyph > 0) return glyph;
            }
        }
        if (symbolic.HasValue) {
            foreach (int prefix in new[] { 0x0000, 0xF000, 0xF100, 0xF200 }) {
                int glyph = LookupSubtable(data, symbolic.Value, prefix | code);
                if (glyph > 0) return glyph;
            }
        }
        if (!macintosh.HasValue) return 0;
        return LookupSubtable(data, macintosh.Value, code);
    }

    private static bool TryGetLookupScalar(string text, out int scalar) {
        if (text is "fi" or "fl") {
            scalar = text == "fi" ? 0xFB01 : 0xFB02;
            return true;
        }
        return TryGetSingleScalar(text, out scalar);
    }

    private static bool TryGetSingleScalar(string text, out int scalar) {
        scalar = 0;
        if (text.Length == 1 && !char.IsSurrogate(text[0])) scalar = text[0];
        else if (text.Length == 2 && char.IsSurrogatePair(text[0], text[1])) scalar = char.ConvertToUtf32(text[0], text[1]);
        else return false;
        // Controls, the replacement character and noncharacters are placeholders, not painted text.
        return scalar >= 0x20 && scalar != 0xFFFD && !(scalar >= 0x7F && scalar < 0xA0) &&
            (scalar & 0xFFFE) != 0xFFFE && !(scalar >= 0xFDD0 && scalar <= 0xFDEF);
    }

    private static bool TryReadTables(byte[] data, out List<(string Tag, int Offset, int Length)> tables) =>
        TryReadTableDirectory(data, out tables, ignoreOutOfRangeNameTable: false);

    internal static bool TryReadTablesForNameRepair(byte[] data, out List<(string Tag, int Offset, int Length)> tables) =>
        TryReadTableDirectory(data, out tables, ignoreOutOfRangeNameTable: true);

    private static bool TryReadTableDirectory(byte[] data, out List<(string Tag, int Offset, int Length)> tables,
        bool ignoreOutOfRangeNameTable) {
        tables = new List<(string Tag, int Offset, int Length)>();
        if (data.Length < 12) return false;
        uint version = ReadUInt32(data, 0);
        if (version != 0x00010000 && version != 0x74727565 && version != OpenTypeCffFlavor) return false;
        int count = ReadUInt16(data, 4);
        // Match the core font reader's table ceiling. Every table is copied when the drawing
        // cmap is rebuilt, so overlapping or repeated records must not amplify a small input.
        if (count == 0 || count > 512 || 12 + count * 16 > data.Length) return false;
        long copiedTableBytes = 0;
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            uint offset = ReadUInt32(data, record + 8);
            uint length = ReadUInt32(data, record + 12);
            string tag = Encoding.ASCII.GetString(data, record, 4);
            if (offset > (uint)data.Length || length > (uint)data.Length - offset) {
                if (ignoreOutOfRangeNameTable && tag == "name") continue;
                return false;
            }
            copiedTableBytes += length;
            if (copiedTableBytes > data.Length) return false;
            tables.Add((tag, (int)offset, (int)length));
        }
        return true;
    }

    private static bool TryReadCodeSubtables(byte[] data, int cmap, int length, out int? symbolic, out int? macintosh,
        out int? unicode) {
        symbolic = null;
        macintosh = null;
        unicode = null;
        int unicodeScore = -1;
        if (length < 4) return false;
        int count = ReadUInt16(data, cmap + 2);
        if (count > OfficeOpenTypeCmap.MaximumSubtables || 4 + count * 8 > length) return false;
        HashSet<int> validFormat4 = OfficeOpenTypeCmap.CollectValidFormat4Subtables(
            data, cmap, length, OfficeOpenTypeCmap.MaximumSubtables, allowOverlaps: true);
        HashSet<int> validFormat12 = OfficeOpenTypeCmap.CollectValidFormat12Subtables(
            data, cmap, length, OfficeOpenTypeCmap.MaximumSubtables, OfficeOpenTypeCmap.MaximumFormat12Groups);
        for (int index = 0; index < count; index++) {
            int record = cmap + 4 + index * 8;
            int platform = ReadUInt16(data, record);
            int encoding = ReadUInt16(data, record + 2);
            uint offset = ReadUInt32(data, record + 4);
            if (offset > (uint)(length - 4)) continue;
            int table = cmap + (int)offset;
            int format = ReadUInt16(data, table);
            if (platform == 0 || platform == 3 && (encoding == 1 || encoding == 10)) {
                bool compact = format is 0 or 6 && HasSubtableBody(data, table, cmap + length);
                if (compact || format == 4 && validFormat4.Contains(table) ||
                    format == 12 && validFormat12.Contains(table)) {
                    int score = compact ? 0 : OfficeOpenTypeCmap.ScoreSubtable(format, platform, encoding, preferFormat12: true);
                    if (score > unicodeScore) {
                        unicode = table;
                        unicodeScore = score;
                    }
                }
                continue;
            }
            if (format != 0 && format != 4 && format != 6 || !HasSubtableBody(data, table, cmap + length)) continue;
            if (platform == 3 && encoding == 0) symbolic ??= table;
            else if (platform == 1 && encoding == 0) macintosh ??= table;
        }
        return true;
    }

    private static bool HasSubtableBody(byte[] data, int table, int cmapEnd) {
        if (table > cmapEnd - 4) return false;
        int length = ReadUInt16(data, table + 2);
        return length >= 6 && table <= cmapEnd - length;
    }

    private static int LookupSubtable(byte[] data, int table, int code) {
        int length = ReadUInt16(data, table + 2);
        switch (ReadUInt16(data, table)) {
            case 12: {
                int groups = checked((int)ReadUInt32(data, table + 12));
                int low = 0;
                int high = groups - 1;
                while (low <= high) {
                    int middle = low + (high - low) / 2;
                    int group = table + 16 + middle * 12;
                    uint start = ReadUInt32(data, group);
                    uint end = ReadUInt32(data, group + 4);
                    if (code < start) high = middle - 1;
                    else if (code > end) low = middle + 1;
                    else {
                        uint glyph = ReadUInt32(data, group + 8) + (uint)code - start;
                        return glyph <= ushort.MaxValue ? (int)glyph : 0;
                    }
                }
                return 0;
            }
            case 0:
                return code < 256 && length >= 262 ? data[table + 6 + code] : 0;
            case 6: {
                if (length < 10) return 0;
                int first = ReadUInt16(data, table + 6);
                int entries = ReadUInt16(data, table + 8);
                if (10 + entries * 2 > length || code < first || code >= first + entries) return 0;
                return ReadUInt16(data, table + 10 + (code - first) * 2);
            }
            case 4: {
                if (length < 16 || code > 0xFFFF) return 0;
                int segments = ReadUInt16(data, table + 6) / 2;
                int ends = table + 14;
                int starts = ends + segments * 2 + 2;
                int deltas = starts + segments * 2;
                int rangeOffsets = deltas + segments * 2;
                if (rangeOffsets + segments * 2 > table + length) return 0;
                for (int segment = 0; segment < segments; segment++) {
                    if (code > ReadUInt16(data, ends + segment * 2)) continue;
                    int start = ReadUInt16(data, starts + segment * 2);
                    if (code < start) return 0;
                    int delta = ReadUInt16(data, deltas + segment * 2);
                    int rangeOffsetPosition = rangeOffsets + segment * 2;
                    int rangeOffset = ReadUInt16(data, rangeOffsetPosition);
                    if (rangeOffset == 0) return (code + delta) & 0xFFFF;
                    int glyphPosition = rangeOffsetPosition + rangeOffset + (code - start) * 2;
                    if (glyphPosition > table + length - 2) return 0;
                    int glyph = ReadUInt16(data, glyphPosition);
                    return glyph == 0 ? 0 : (glyph + delta) & 0xFFFF;
                }
                return 0;
            }
            default:
                return 0;
        }
    }

    private static bool IsWhiteSpaceScalar(int scalar) => scalar <= 0xFFFF && char.IsWhiteSpace((char)scalar);

    // A glyf glyph is empty when its loca range has no data.
    private static Func<int, bool> CreateEmptyGlyphTest(byte[] data, List<(string Tag, int Offset, int Length)> tables, int glyphCount) {
        // A zero-length glyf outline can still be painted by COLR layers. Use the same validated
        // color-glyph reader as raster/vector drawing, so ordinary empty spaces stay empty.
        bool hasColorTable = tables.Exists(static table => string.Equals(table.Tag, "COLR", StringComparison.Ordinal));
        IOfficeColorFontProgram? colorFont = hasColorTable ? OfficeTrueTypeFont.LoadOrNull(data) : null;
        // CID programs can lack a source cmap until Rebuild adds one; preserve potential color ink.
        bool unknownColorGlyphs = hasColorTable && colorFont is null;
        var head = tables.Find(static table => string.Equals(table.Tag, "head", StringComparison.Ordinal));
        var loca = tables.Find(static table => string.Equals(table.Tag, "loca", StringComparison.Ordinal));
        if (head.Length < 54 || loca.Length == 0) return static _ => false;
        bool longOffsets = ReadUInt16(data, head.Offset + 50) != 0;
        int entrySize = longOffsets ? 4 : 2;
        return glyph => {
            if (glyph < 0 || glyph >= glyphCount || (glyph + 2) * entrySize > loca.Length) return false;
            int offset = loca.Offset + glyph * entrySize;
            uint start = longOffsets ? ReadUInt32(data, offset) : (uint)ReadUInt16(data, offset) * 2;
            uint end = longOffsets ? ReadUInt32(data, offset + entrySize) : (uint)ReadUInt16(data, offset + entrySize) * 2;
            return end <= start && !unknownColorGlyphs && colorFont?.HasColorGlyph(glyph) != true;
        };
    }

    private static int ReadGlyphCount(byte[] data, List<(string Tag, int Offset, int Length)> tables) {
        foreach (var table in tables) {
            if (string.Equals(table.Tag, "maxp", StringComparison.Ordinal) && table.Length >= 6) return ReadUInt16(data, table.Offset + 4);
        }
        return 0;
    }

    /// <summary>
    /// Returns the glyph a symbolic simple TrueType font draws for a one-byte code, the way PDF viewers select it: the (3,0)
    /// cmap at the code or its 0xF000, 0xF100 or 0xF200 alias, then the (1,0) cmap. Returns 0 when the code maps to no glyph.
    /// </summary>
    internal static int ResolveSymbolicCodeGlyph(byte[] program, int code) {
        if (code is < 0 or > 255 || !TryReadTables(program, out List<(string Tag, int Offset, int Length)> tables)) return 0;
        int cmapIndex = tables.FindIndex(static table => string.Equals(table.Tag, "cmap", StringComparison.Ordinal));
        if (cmapIndex < 0 ||
            !TryReadCodeSubtables(program, tables[cmapIndex].Offset, tables[cmapIndex].Length, out int? symbolic, out int? macintosh, out int? unicode)) return 0;
        return ResolveGlyph(program, (byte)code, symbolic, macintosh, unicode, isSymbolic: true, static _ => string.Empty);
    }

    /// <summary>Returns the glyph a simple TrueType font draws for a code when its glyph name is looked up in the Unicode or Macintosh cmap, or 0.</summary>
    internal static int ResolveNamedCodeGlyph(byte[] program, int code, Func<byte, string> decodeEncoding) {
        if (code is < 0 or > 255 || decodeEncoding((byte)code).Length == 0 || !TryReadTables(program, out List<(string Tag, int Offset, int Length)> tables)) return 0;
        int cmapIndex = tables.FindIndex(static table => string.Equals(table.Tag, "cmap", StringComparison.Ordinal));
        if (cmapIndex < 0 ||
            !TryReadCodeSubtables(program, tables[cmapIndex].Offset, tables[cmapIndex].Length, out _, out int? macintosh, out int? unicode)) return 0;
        return ResolveGlyph(program, (byte)code, symbolic: null, macintosh, unicode, isSymbolic: false, decodeEncoding);
    }

    /// <summary>
    /// Returns the program with a (3,1) cmap record, and a (3,10) record for a format-12 subtable, pointing at its existing Unicode-platform (0,x) subtable, for
    /// programs whose only Unicode cmap uses the Unicode platform. Glyph selection is unchanged; returns null when the
    /// program already has a (3,1) or (1,0) subtable or has no usable Unicode subtable.
    /// </summary>
    internal static byte[]? TryAddWindowsUnicodeRecord(byte[] program) {
        if (!TryReadTables(program, out List<(string Tag, int Offset, int Length)> tables)) return null;
        int cmapIndex = tables.FindIndex(static table => string.Equals(table.Tag, "cmap", StringComparison.Ordinal));
        if (cmapIndex < 0) return null;
        (_, int cmap, int length) = tables[cmapIndex];
        if (length < 4) return null;
        int count = ReadUInt16(program, cmap + 2);
        if (count == 0 || count + 2 > OfficeOpenTypeCmap.MaximumSubtables || 4 + count * 8 > length) return null;
        uint? unicodeOffset = null;
        int unicodeFormat = 0;
        for (int index = 0; index < count; index++) {
            int record = cmap + 4 + index * 8;
            int platform = ReadUInt16(program, record);
            int encoding = ReadUInt16(program, record + 2);
            if (platform == 3 && encoding == 1 || platform == 1 && encoding == 0) return null;
            uint offset = ReadUInt32(program, record + 4);
            if (platform != 0 || offset > (uint)(length - 4)) continue;
            int format = ReadUInt16(program, cmap + (int)offset);
            // Prefer the BMP format-4 subtable, the one a (3,1) record conventionally lists.
            if ((format == 4 || format == 12) && (unicodeOffset is null || format == 4 && unicodeFormat != 4)) {
                unicodeOffset = offset;
                unicodeFormat = format;
            }
        }
        if (unicodeOffset is null) return null;
        var records = new List<(int Platform, int Encoding, uint Offset)>();
        for (int index = 0; index < count; index++) {
            int record = cmap + 4 + index * 8;
            records.Add((ReadUInt16(program, record), ReadUInt16(program, record + 2), ReadUInt32(program, record + 4)));
        }
        // PDF/A-4 requires a (3,1) record. A font with only a format-12 subtable gets (3,1) and (3,10) records for it, so
        // the result is recognised on the next pass instead of being patched again.
        records.Add((3, 1, unicodeOffset.Value));
        if (unicodeFormat == 12 && !records.Any(static record => record.Platform == 3 && record.Encoding == 10)) records.Add((3, 10, unicodeOffset.Value));
        // Every added 8-byte record moves the subtable data that follows the directory.
        uint shift = (uint)((records.Count - count) * 8);
        for (int index = 0; index < records.Count; index++) records[index] = (records[index].Platform, records[index].Encoding, records[index].Offset + shift);
        records.Sort(static (left, right) => left.Platform != right.Platform ? left.Platform.CompareTo(right.Platform) : left.Encoding.CompareTo(right.Encoding));
        using var body = new MemoryStream();
        WriteUInt16(body, 0);
        WriteUInt16(body, (ushort)records.Count);
        foreach ((int platform, int encoding, uint offset) in records) {
            WriteUInt16(body, (ushort)platform);
            WriteUInt16(body, (ushort)encoding);
            WriteUInt32(body, offset);
        }
        int subtables = 4 + count * 8;
        body.Write(program, cmap + subtables, length - subtables);
        var bodies = new List<(string Tag, byte[] Body)>(tables.Count);
        foreach (var table in tables) {
            if (string.Equals(table.Tag, "cmap", StringComparison.Ordinal)) {
                bodies.Add((table.Tag, body.ToArray()));
                continue;
            }
            var copy = new byte[table.Length];
            Buffer.BlockCopy(program, table.Offset, copy, 0, table.Length);
            bodies.Add((table.Tag, copy));
        }
        bodies.Sort(static (left, right) => string.CompareOrdinal(left.Tag, right.Tag));
        bool cff = ReadUInt32(program, 0) == OpenTypeCffFlavor;
        return Assemble(bodies, cff ? OpenTypeCffFlavor : 0x00010000U);
    }

    /// <summary>Builds a cmap with a single (3,0) symbol subtable mapping each code at its 0xF000 alias to a glyph.</summary>
    internal static byte[] BuildSymbolCmap(IReadOnlyDictionary<int, int> codeGlyphs) {
        var mappings = codeGlyphs.Where(static pair => pair.Key is >= 0 and <= 255 && pair.Value > 0)
            .Select(static pair => new KeyValuePair<int, int>(0xF000 | pair.Key, pair.Value))
            .OrderBy(static pair => pair.Key).ToList();
        byte[] format4 = BuildFormat4(mappings);
        using var output = new MemoryStream();
        WriteUInt16(output, 0);
        WriteUInt16(output, 1);
        WriteUInt16(output, 3);
        WriteUInt16(output, 0);
        WriteUInt32(output, 12U);
        output.Write(format4, 0, format4.Length);
        return output.ToArray();
    }

    internal static byte[] BuildUnicodeCmap(SortedList<int, int> mappings) {
        var basic = mappings.Where(static mapping => mapping.Key < 0xFFFF).ToList();
        // Reserve U+FFFF for format 4's sentinel; format 12 carries an explicit mapping.
        // Keep synthesized format 4 tables compact; larger mappings use format 12.
        byte[]? format4 = basic.Count < OfficeOpenTypeCmap.MaximumSubtables * 16 ? BuildFormat4(basic) : null;
        bool needsFull = format4 == null || basic.Count != mappings.Count;
        byte[]? format12 = needsFull ? BuildFormat12(mappings) : null;
        using var output = new MemoryStream();
        int records = (format4 == null ? 0 : 1) + (format12 == null ? 0 : 1);
        WriteUInt16(output, 0);
        WriteUInt16(output, (ushort)records);
        int offset = 4 + records * 8;
        if (format4 != null) {
            WriteUInt16(output, 3);
            WriteUInt16(output, 1);
            WriteUInt32(output, (uint)offset);
        }
        int fullOffset = offset + (format4?.Length ?? 0);
        if (format12 != null) {
            WriteUInt16(output, 3);
            WriteUInt16(output, 10);
            WriteUInt32(output, (uint)fullOffset);
        }
        if (format4 != null) output.Write(format4, 0, format4.Length);
        if (format12 != null) output.Write(format12, 0, format12.Length);
        return output.ToArray();
    }

    // One segment per mapped character keeps the table simple; simple fonts map at most 256 codes.
    private static byte[] BuildFormat4(List<KeyValuePair<int, int>> mappings) {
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
        if (groups.Count > OfficeOpenTypeCmap.MaximumFormat12Groups)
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

    private static byte[] Assemble(List<(string Tag, byte[] Body)> tables, uint flavor = 0x00010000U) {
        var segments = new List<(string Tag, byte[] Source, int Offset, int Length)>(tables.Count);
        foreach ((string tag, byte[] body) in tables) segments.Add((tag, body, 0, body.Length));
        return Assemble(segments, flavor);
    }

    /// <summary>Writes an sfnt from table bodies given as ranges of their source buffers, which are not modified.</summary>
    internal static byte[] Assemble(List<(string Tag, byte[] Source, int Offset, int Length)> tables, uint flavor) {
        int count = tables.Count;
        int power = 1;
        int entrySelector = 0;
        while (power * 2 <= count) {
            power *= 2;
            entrySelector++;
        }
        // Lay the font out once: the directory, then each table on a four-byte boundary.
        var offsets = new int[count];
        long position = 12L + count * 16L;
        for (int index = 0; index < count; index++) {
            offsets[index] = checked((int)position);
            position = (position + tables[index].Length + 3) & ~3L;
        }
        var result = new byte[checked((int)position)];
        WriteUInt32(result, 0, flavor);
        WriteUInt16(result, 4, (ushort)count);
        WriteUInt16(result, 6, (ushort)(power * 16));
        WriteUInt16(result, 8, (ushort)entrySelector);
        WriteUInt16(result, 10, (ushort)(count * 16 - power * 16));
        int headOffset = -1;
        for (int index = 0; index < count; index++) {
            (string tag, byte[] source, int sourceOffset, int length) = tables[index];
            Buffer.BlockCopy(source, sourceOffset, result, offsets[index], length);
            if (string.Equals(tag, "head", StringComparison.Ordinal) && length >= 12) {
                // The head checksum adjustment is summed as zero, then set from the whole-font sum below.
                headOffset = offsets[index];
                WriteUInt32(result, headOffset + 8, 0);
            }
        }
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            Encoding.ASCII.GetBytes(tables[index].Tag, 0, 4, result, record);
            // Table padding is zero, so the padded range sums like the zero-extended table body.
            WriteUInt32(result, record + 4, Checksum(result, offsets[index], tables[index].Length));
            WriteUInt32(result, record + 8, (uint)offsets[index]);
            WriteUInt32(result, record + 12, (uint)tables[index].Length);
        }
        if (headOffset >= 0) WriteUInt32(result, headOffset + 8, unchecked(ChecksumMagic - Checksum(result, 0, result.Length)));
        return result;
    }

    /// <summary>Sums big-endian 32-bit words, treating a partial last word as zero-padded.</summary>
    private static uint Checksum(byte[] data, int offset, int length) {
        uint sum = 0;
        int end = offset + length;
        int index = offset;
        for (; index <= end - 4; index += 4) {
            sum = unchecked(sum + (((uint)data[index] << 24) | ((uint)data[index + 1] << 16) | ((uint)data[index + 2] << 8) | data[index + 3]));
        }
        if (index < end) {
            uint value = 0;
            for (int shift = 24; index < end; index++, shift -= 8) value |= (uint)data[index] << shift;
            sum = unchecked(sum + value);
        }
        return sum;
    }

    private static int ReadUInt16(byte[] data, int offset) => (data[offset] << 8) | data[offset + 1];

    private static uint ReadUInt32(byte[] data, int offset) =>
        ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) | ((uint)data[offset + 2] << 8) | data[offset + 3];

    private static void WriteUInt16(Stream output, ushort value) {
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)value);
    }

    private static void WriteUInt32(Stream output, uint value) {
        output.WriteByte((byte)(value >> 24));
        output.WriteByte((byte)(value >> 16));
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)value);
    }

    private static void WriteUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)(value >> 24);
        data[offset + 1] = (byte)(value >> 16);
        data[offset + 2] = (byte)(value >> 8);
        data[offset + 3] = (byte)value;
    }
}

/// <summary>A drawing-ready TrueType program with its synthesized Unicode mappings.</summary>
internal sealed class PdfDrawingFontProgram {
    internal PdfDrawingFontProgram(byte[] program, SortedList<int, int> unicodeGlyphs, Func<int, int> glyphForCode,
        Func<int, bool> isEmptyGlyph, byte[]? cidToGlyphMap = null, long originalProgramByteCount = 0, PdfPredefinedCMap? codeMap = null) {
        Program = program;
        CodeMap = codeMap;
        UnicodeGlyphs = unicodeGlyphs;
        GlyphForCode = glyphForCode;
        IsEmptyGlyph = isEmptyGlyph;
        CidToGlyphMap = cidToGlyphMap;
        OriginalProgramByteCount = originalProgramByteCount;
    }

    internal byte[] Program { get; }

    /// <summary>Original sfnt bytes retained by the glyph delegates, separate from the rebuilt program.</summary>
    internal long OriginalProgramByteCount { get; }

    /// <summary>Unicode scalar to glyph id entries of the synthesized cmap.</summary>
    internal IReadOnlyDictionary<int, int> UnicodeGlyphs { get; }

    /// <summary>Resolves the glyph a PDF character code or CID paints, or 0.</summary>
    internal Func<int, int> GlyphForCode { get; }

    /// <summary>The predefined CMap that selects CIDs from codes, or null when the code is the CID or a simple-font code.</summary>
    internal PdfPredefinedCMap? CodeMap { get; }

    /// <summary>Resolves the glyph that one complete PDF code paints, or 0.</summary>
    internal int GlyphForCodeBytes(byte[] code) {
        // Codes select CIDs through the CMap; the family identity includes it, so one family has one code map.
        if (CodeMap != null) return CodeMap.TryGetPaintedCid(code, 0, code.Length, out int cid) ? GlyphForCode(cid) : 0;
        return code.Length switch {
            1 => GlyphForCode(code[0]),
            2 => GlyphForCode((code[0] << 8) | code[1]),
            _ => 0
        };
    }

    /// <summary>True when a glyph has no outline data.</summary>
    internal Func<int, bool> IsEmptyGlyph { get; }

    /// <summary>The complete CID-to-glyph map, including CIDs absent from the synthesized Unicode cmap.</summary>
    internal byte[]? CidToGlyphMap { get; }
}
