using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Gives the spaces no available font covers their Unicode width without painting anything. Each source font gets a
/// companion font that holds only empty glyphs and the source's own line metrics, so measuring, line breaking,
/// decoration and text extraction treat the space as any other character and the line keeps its height.
/// </summary>
internal static class PdfBlankSpaceFont {
    // Advances in 1/1000 em. The figure and punctuation spaces follow the source font's digit and full stop when it has them.
    private static readonly SortedList<int, int> Advances = new() {
        [0x0020] = 250, [0x00A0] = 250,
        [0x2000] = 500, [0x2001] = 1000, [0x2002] = 500, [0x2003] = 1000,
        [0x2004] = 333, [0x2005] = 250, [0x2006] = 167,
        [0x2007] = 500, [0x2008] = 250, [0x2009] = 200, [0x200A] = 100,
        [0x202F] = 200, [0x205F] = 222, [0x3000] = 1000
    };

    private static readonly ConditionalWeakTable<object, PdfEmbeddedFontFallbackCandidate> Companions = new();
    private static readonly ConditionalWeakTable<object, PdfEmbeddedFontFallbackCandidate> FallbackCompanions = new();
    private static readonly Dictionary<PdfStandardFont, PdfEmbeddedFontFallbackCandidate> StandardCompanions = new();

    // Companions by content, so that every page and nested frame of a document resolves the same one.
    private static readonly Dictionary<string, WeakReference<PdfEmbeddedFontFallbackCandidate>> Shared = new(StringComparer.Ordinal);
    private static readonly ConditionalWeakTable<byte[], object> BlankFonts = new();
    private static int _nextSharedCleanup = 256;

    /// <summary>
    /// Whether the family holds only blank spaces. Such a family is small and there are at most two for each font of the
    /// document, so it does not count towards the limit on named families and never takes the place of a visible font.
    /// </summary>
    internal static bool IsBlankFont(PdfEmbeddedFontFamily family) => BlankFonts.TryGetValue(family.RegularSnapshot, out _);

    /// <summary>Whether the text element is one space that paints nothing in any font.</summary>
    internal static bool IsBlankSpace(string element) => element.Length == 1 && Advances.ContainsKey(element[0]);

    /// <summary>Whether the character is a blank space other than the ordinary and the no-break space, which nearly every font has.</summary>
    internal static bool IsFixedWidthSpace(char character) => character > '\u00A0' && Advances.ContainsKey(character);

    /// <summary>The companion of an embedded font. An automatic fallback has no East Asian leading, so neither has its companion.</summary>
    internal static PdfEmbeddedFontFallbackCandidate For(PdfTrueTypeFontProgram font, bool isAutomaticFallback) =>
        (isAutomaticFallback ? FallbackCompanions : Companions).GetValue(font.SharedIdentity, _ => Create(font.FontName, font.FontDataForInspection,
            scalar => font.TryGetGlyphId(scalar, out int glyph) && glyph > 0 ? font.GetGlyphWidth1000(glyph) : null, !isAutomaticFallback));

    internal static PdfEmbeddedFontFallbackCandidate For(PdfOpenTypeCffFontProgram font, bool isAutomaticFallback) =>
        (isAutomaticFallback ? FallbackCompanions : Companions).GetValue(font.SharedIdentity, _ => Create(font.FontName, font.FontDataForInspection,
            scalar => font.TryGetGlyphId(scalar, out int glyph) && glyph > 0 ? font.GetGlyphWidth1000(glyph) : null, !isAutomaticFallback));

    /// <summary>The companion of a standard font that is not embedded, whose line metrics are given in 1/1000 em.</summary>
    internal static PdfEmbeddedFontFallbackCandidate For(PdfStandardFont font, int ascent, int descent) {
        lock (StandardCompanions) {
            if (!StandardCompanions.TryGetValue(font, out PdfEmbeddedFontFallbackCandidate? companion)) {
                var head = new byte[54];
                Write32(head, 0, 0x00010000);
                Write32(head, 4, 0x00010000);
                Write32(head, 12, 0x5F0F3CF5);
                Write16(head, 18, 1000);
                Write16(head, 46, 8);
                Write16(head, 48, 2);
                var hhea = new byte[36];
                Write32(hhea, 0, 0x00010000);
                Write16(hhea, 4, ascent);
                Write16(hhea, 6, -descent);
                Write16(hhea, 18, 1);
                var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal) { ["head"] = head, ["hhea"] = hhea };
                companion = Create(font.ToString(), tables, 1000,
                    scalar => (int)Math.Round(PdfWriter.EstimateSimpleTextWidth1000(((char)scalar).ToString(), font)));
                StandardCompanions.Add(font, companion);
            }
            return companion;
        }
    }

    private static PdfEmbeddedFontFallbackCandidate Create(string fontName, byte[] source, Func<int, int?> advanceOf, bool keepsLineMetrics) {
        // The tables that decide line height and underline position, for every reading of them.
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        int count = source[4] << 8 | source[5];
        for (int record = 12; record < 12 + count * 16; record += 16) {
            string tag = Encoding.ASCII.GetString(source, record, 4);
            if (tag is not ("OS/2" or "VDMX" or "head" or "hhea" or "post")) continue;
            var table = new byte[Read32(source, record + 12)];
            Buffer.BlockCopy(source, Read32(source, record + 8), table, 0, table.Length);
            tables[tag] = table;
        }
        // Nothing of the source's outlines or glyph names is copied.
        if (tables.TryGetValue("OS/2", out byte[]? os2) && os2.Length >= 10) Write16(os2, 8, 0);
        if (tables.TryGetValue("post", out byte[]? post) && post.Length >= 32) {
            Array.Resize(ref post, 32);
            Write32(post, 0, 0x00030000);
            tables["post"] = post;
        }
        byte[] head = tables["head"];
        return Create(fontName, tables, head[18] << 8 | head[19], advanceOf, keepsLineMetrics);
    }

    private static PdfEmbeddedFontFallbackCandidate Create(string fontName, SortedDictionary<string, byte[]> tables,
        int unitsPerEm, Func<int, int?> advanceOf, bool keepsLineMetrics = true) {
        // Glyph 0 is the missing glyph every font starts with.
        int glyphCount = Advances.Count + 1;
        var metrics = new byte[glyphCount * 4];
        var mappings = new SortedList<int, int>();
        int widest = 0;
        foreach (KeyValuePair<int, int> space in Advances) {
            int advance = space.Key switch {
                0x2007 => advanceOf('0'),
                0x2008 => advanceOf('.'),
                _ => null
            } ?? space.Value;
            int units = Math.Min(ushort.MaxValue, (int)Math.Round(advance * unitsPerEm / 1000D, MidpointRounding.AwayFromZero));
            int glyph = mappings.Count + 1;
            Write16(metrics, glyph * 4, units);
            mappings.Add(space.Key, glyph);
            widest = Math.Max(widest, units);
        }

        var profile = new byte[32];
        Write32(profile, 0, 0x00010000);
        Write16(profile, 4, glyphCount);
        Write16(profile, 14, 1);
        Write16(tables["head"], 50, 1);
        Write16(tables["hhea"], 10, widest);
        Write16(tables["hhea"], 34, glyphCount);
        tables["cmap"] = PdfTrueTypeUnicodeCmap.BuildUnicodeCmap(mappings);
        tables["glyf"] = new byte[4];
        tables["hmtx"] = metrics;
        tables["loca"] = new byte[(glyphCount + 1) * 4];
        tables["maxp"] = profile;
        // Different fonts can have the same name, so the content tells their companions apart.
        string contentId = PdfArtifactFingerprint.ComputeSha256(OfficeTrueTypeFont.WriteFontFile(tables)).Substring(0, 16);
        string familyName = fontName + (keepsLineMetrics ? " Spaces " : " Fallback Spaces ") + contentId;
        tables["name"] = CreateNames(familyName);
        lock (Shared) {
            if (Shared.TryGetValue(familyName, out var reference) && reference.TryGetTarget(out PdfEmbeddedFontFallbackCandidate? existing)) return existing;
            byte[] font = OfficeTrueTypeFont.WriteFontFile(tables);
            BlankFonts.Add(font, BlankFonts);
            PdfEmbeddedFontFallbackCandidate companion = PdfEmbeddedFontFallbackCandidate.CreateCompanion(
                PdfEmbeddedFontFamily.FromOwnedFaces(familyName, font, null, null, null), keepsLineMetrics: keepsLineMetrics);
            Shared[familyName] = new WeakReference<PdfEmbeddedFontFallbackCandidate>(companion);
            if (Shared.Count >= _nextSharedCleanup) {
                foreach (string name in Shared.Where(entry => !entry.Value.TryGetTarget(out _)).Select(entry => entry.Key).ToArray()) Shared.Remove(name);
                _nextSharedCleanup = Math.Max(256, Shared.Count * 2);
            }
            return companion;
        }
    }

    private static byte[] CreateNames(string familyName) {
        var names = new (int Id, string Value)[] {
            (1, familyName), (2, "Regular"), (4, familyName), (6, familyName.Replace(" ", string.Empty))
        };
        int storage = 6 + names.Length * 12;
        var table = new byte[storage + names.Sum(name => name.Value.Length * 2)];
        Write16(table, 2, names.Length);
        Write16(table, 4, storage);
        int offset = 0;
        for (int index = 0; index < names.Length; index++) {
            int record = 6 + index * 12;
            byte[] value = Encoding.BigEndianUnicode.GetBytes(names[index].Value);
            Write16(table, record, 3);
            Write16(table, record + 2, 1);
            Write16(table, record + 4, 0x0409);
            Write16(table, record + 6, names[index].Id);
            Write16(table, record + 8, value.Length);
            Write16(table, record + 10, offset);
            Buffer.BlockCopy(value, 0, table, storage + offset, value.Length);
            offset += value.Length;
        }
        return table;
    }

    private static int Read32(byte[] data, int offset) =>
        data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3];

    private static void Write16(byte[] data, int offset, int value) {
        data[offset] = unchecked((byte)(value >> 8));
        data[offset + 1] = unchecked((byte)value);
    }

    private static void Write32(byte[] data, int offset, int value) {
        Write16(data, offset, value >> 16);
        Write16(data, offset + 2, value);
    }
}
