using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.TestAssets;

internal static class SymbolFontTestAsset {
    /// <summary>Gives a font the only character map Symbol and Wingdings have for Windows: (3,0), with glyphs at U+F000 plus the code.</summary>
    internal static byte[] Create(byte[] data, string codes) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(data)!;
        var glyphs = new SortedDictionary<int, int>();
        foreach (char code in codes) {
            if (!font.TryGetGlyphMetrics(code, out int glyph, out _)) throw new ArgumentException("The font has no glyph for " + code + ".", nameof(codes));
            glyphs[0xF000 + code] = glyph;
        }
        byte[] cmap = PdfTrueTypeUnicodeCmap.BuildUnicodeCmap(glyphs);
        cmap[7] = 0; // The encoding of the single Windows record: symbol instead of Unicode.
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        for (int record = 12; record < 12 + (data[4] << 8 | data[5]) * 16; record += 16) {
            int Read(int offset) => data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3];
            string tag = Encoding.ASCII.GetString(data, record, 4);
            tables[tag] = tag == "cmap" ? cmap : data.AsSpan(Read(record + 8), Read(record + 12)).ToArray();
        }
        return OfficeTrueTypeFont.WriteFontFile(tables);
    }
}
